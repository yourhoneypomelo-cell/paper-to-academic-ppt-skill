"""Runtime state, budget stop-loss, tool/font probe, 5-shape contract resolver,
and isolated LibreOffice subprocess launcher.

Tier-0 module: pure Python standard library only.
"""

from __future__ import annotations

import glob
import importlib.metadata as importlib_md
import importlib.util
import json
import os
import pathlib
import re
import shutil
import signal
import subprocess
import sys
import tempfile
import time
from typing import Any

from . import SCHEMA_RESULT_V2, VERSION, atomic_write_json, read_json

WALL_BUDGET_S = 900
CALL_BUDGET = 64
STARTUP_OFFSET_S = 25
MAX_STDOUT_BYTES = 2048

METRIC_COMPAT_MAP = {
    "calibri": ("carlito", "liberation sans", "dejavu sans"),
    "cambria": ("caladea", "liberation serif", "dejavu serif"),
    "arial": ("liberation sans", "arimo", "noto sans"),
    "helvetica": ("liberation sans", "nimbus sans", "noto sans"),
    "times new roman": ("liberation serif", "tinos", "noto serif"),
    "times": ("liberation serif", "tinos", "noto serif"),
    "courier new": ("liberation mono", "cousine", "dejavu sans mono"),
    "consolas": ("dejavu sans mono", "cousine", "liberation mono"),
    "microsoft yahei": ("noto sans cjk sc", "source han sans sc", "wenquanyi micro hei", "microsoft yahei"),
    "simsun": ("noto serif cjk sc", "source han serif sc", "ar pl uming cn", "simsun"),
    "simhei": ("noto sans cjk sc", "wenquanyi zen hei", "simhei"),
    "dengxian": ("noto sans cjk sc", "source han sans sc", "dengxian"),
    "pingfang sc": ("noto sans cjk sc", "source han sans sc", "pingfang sc"),
}

CONDENSED_RE = re.compile(r"(condensed|narrow|\bcn\b|compressed|compact)", re.I)

TALK_SCRIPT_KEYWORDS = (
    "talk script",
    "speech script",
    "verbatim script",
    "talk_script",
    "presentation script",
    "\u8bb2\u7a3f",
    "\u9010\u5b57\u7a3f",
    "\u6f14\u8bb2\u7a3f",
)

NOTES_MANDATE_KEYWORDS = (
    "speaker notes",
    "presenter notes",
    "slide notes",
    "\u6f14\u8bb2\u5907\u6ce8",
    "\u8bb2\u89e3\u5907\u6ce8",
    "\u5907\u6ce8",
)

PPT_TEMPLATE_EXTS = {".pptx", ".potx", ".ppsx", ".pptm", ".potm", ".ppsm", ".ppt", ".odp"}
AUX_TEXT_EXTS = {".md", ".txt", ".json", ".csv", ".tsv", ".docx", ".html", ".htm", ".tex", ".xlsx"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp", ".tif", ".tiff", ".svg"}


def compute_directive(
    elapsed_s: float,
    model_calls_est: int,
    first_pptx_saved: bool,
    repair_round: int,
) -> str:
    """Strict 6-level top-down priority stop-loss decision (zero shadowing)."""
    if elapsed_s >= 780 or model_calls_est >= 58:
        return "EMERGENCY_FINALIZE"
    if elapsed_s >= 600 or model_calls_est >= 48:
        return "FINALIZE_NOW"
    if (elapsed_s >= 330 or model_calls_est >= 28) and not first_pptx_saved:
        return "SAVE_DRAFT_NOW"
    if first_pptx_saved and repair_round < 2:
        return "CONTINUE"
    if first_pptx_saved and repair_round >= 2:
        return "FINALIZE_NOW"
    return "CONTINUE"


def update_run_state(
    work_dir: pathlib.Path,
    *,
    turn_hint: int | None = None,
    first_pptx_saved: bool | None = None,
    repair_round: int | None = None,
    increment_script_calls: bool = True,
    now_epoch: float | None = None,
) -> tuple[dict[str, Any], str]:
    """Atomically update /app/work/.run_state.json and return the 1-line [BUDGET] footer."""
    state_path = work_dir / ".run_state.json"
    now = time.time() if now_epoch is None else now_epoch
    state = read_json(state_path)
    if not isinstance(state, dict) or "started_epoch_s" not in state:
        state = {
            "started_epoch_s": now - STARTUP_OFFSET_S,
            "script_invocations": 0,
            "model_calls_est": 2,
            "first_pptx_saved": False,
            "repair_round": 0,
            "directive": "CONTINUE",
        }
    if increment_script_calls:
        state["script_invocations"] = int(state.get("script_invocations", 0)) + 1
    prev_est = int(state.get("model_calls_est", 2))
    if turn_hint is not None and turn_hint > 0:
        state["model_calls_est"] = max(prev_est, int(turn_hint))
    elif increment_script_calls:
        state["model_calls_est"] = max(prev_est, int(state["script_invocations"]) * 2)
    if first_pptx_saved is not None:
        state["first_pptx_saved"] = bool(state.get("first_pptx_saved", False) or first_pptx_saved)
    if repair_round is not None:
        state["repair_round"] = max(int(state.get("repair_round", 0)), int(repair_round))

    elapsed_s = max(0, int(round(now - float(state["started_epoch_s"]))))
    remaining_s = max(0, WALL_BUDGET_S - elapsed_s)
    directive = compute_directive(
        elapsed_s=elapsed_s,
        model_calls_est=int(state["model_calls_est"]),
        first_pptx_saved=bool(state["first_pptx_saved"]),
        repair_round=int(state["repair_round"]),
    )
    state["elapsed_s"] = elapsed_s
    state["remaining_s"] = remaining_s
    state["directive"] = directive
    atomic_write_json(state_path, state)

    footer = (
        f"[BUDGET elapsed={elapsed_s}s/{WALL_BUDGET_S}s remaining={remaining_s}s "
        f"script_calls={state['script_invocations']} model_calls_est={state['model_calls_est']} "
        f"first_pptx={str(state['first_pptx_saved']).lower()} repair={state['repair_round']}/2 "
        f"directive={directive}]"
    )
    return state, footer


def format_bounded_stdout(lines: list[str], budget_line: str, max_bytes: int = MAX_STDOUT_BYTES) -> str:
    """Keep CLI stdout strictly <= max_bytes UTF-8 while always preserving budget_line."""
    tail = budget_line.strip() + "\n"
    tail_bytes = len(tail.encode("utf-8"))
    allowed = max(0, max_bytes - tail_bytes)
    kept: list[str] = []
    used = 0
    trunc_marker = "...[truncated; see /app/work/logs]\n"
    marker_bytes = len(trunc_marker.encode("utf-8"))
    for line in lines:
        chunk = line.rstrip("\r\n") + "\n"
        cb = len(chunk.encode("utf-8"))
        if used + cb <= allowed:
            kept.append(chunk)
            used += cb
        else:
            if used + marker_bytes <= allowed:
                kept.append(trunc_marker)
            elif kept:
                kept[-1] = trunc_marker if len(trunc_marker.encode("utf-8")) <= allowed else ""
            break
    out = "".join(kept) + tail
    while len(out.encode("utf-8")) > max_bytes and kept:
        kept.pop()
        out = "".join(kept) + tail
    return out


def run_subprocess_safe(
    argv: list[str],
    *,
    timeout: int = 120,
    env: dict[str, str] | None = None,
    cwd: pathlib.Path | None = None,
) -> dict[str, Any]:
    """Run subprocess in its own process group and hard-kill the group on timeout."""
    kwargs: dict[str, Any] = {
        "stdout": subprocess.PIPE,
        "stderr": subprocess.PIPE,
        "text": True,
        "encoding": "utf-8",
        "errors": "replace",
        "env": env,
        "cwd": str(cwd) if cwd else None,
    }
    if os.name == "nt":
        kwargs["creationflags"] = subprocess.CREATE_NEW_PROCESS_GROUP
    else:
        kwargs["start_new_session"] = True
    proc = None
    try:
        proc = subprocess.Popen(argv, **kwargs)
        stdout, stderr = proc.communicate(timeout=timeout)
        return {
            "ok": proc.returncode == 0,
            "rc": proc.returncode,
            "timed_out": False,
            "stdout": stdout,
            "stderr": stderr,
        }
    except FileNotFoundError:
        return {"ok": False, "rc": -1, "timed_out": False, "stdout": "", "stderr": "FileNotFoundError"}
    except subprocess.TimeoutExpired:
        if proc is not None:
            try:
                if os.name == "nt":
                    subprocess.run(
                        ["taskkill", "/F", "/T", "/PID", str(proc.pid)],
                        stdout=subprocess.DEVNULL,
                        stderr=subprocess.DEVNULL,
                        timeout=10,
                    )
                else:
                    os.killpg(proc.pid, signal.SIGKILL)
            except OSError:
                try:
                    proc.kill()
                except OSError:
                    pass
            try:
                proc.communicate(timeout=5)
            except Exception:  # noqa: BLE001
                pass
        return {
            "ok": False,
            "rc": -2,
            "timed_out": True,
            "stdout": "",
            "stderr": f"TimeoutExpired({timeout}s)",
        }


def find_libreoffice_kit_cli() -> str | None:
    """Locate bundled @deepseek-ai/libreoffice-kit/lib/cli.js if installed with dsh."""
    candidates: list[str] = []
    env_override = os.environ.get("P2S_LOKIT_CLI")
    if env_override:
        candidates.append(env_override)
    dsh_bin = shutil.which("dsh")
    if dsh_bin:
        dp = pathlib.Path(dsh_bin).resolve()
        for anc in (dp.parent, dp.parent.parent, dp.parent.parent.parent):
            candidates.append(
                str(anc / "node_modules/@deepseek-ai/dsh/node_modules/@deepseek-ai/libreoffice-kit/lib/cli.js")
            )
            candidates.append(
                str(anc / "lib/node_modules/@deepseek-ai/dsh/node_modules/@deepseek-ai/libreoffice-kit/lib/cli.js")
            )
            candidates.append(
                str(anc / "node_modules/@deepseek-ai/libreoffice-kit/lib/cli.js")
            )
    if os.name == "nt":
        candidates.append(
            r"D:\npm-global\node_modules\@deepseek-ai\dsh\node_modules\@deepseek-ai\libreoffice-kit\lib\cli.js"
        )
    else:
        candidates.extend(
            [
                "/usr/local/lib/node_modules/@deepseek-ai/dsh/node_modules/@deepseek-ai/libreoffice-kit/lib/cli.js",
                "/usr/lib/node_modules/@deepseek-ai/dsh/node_modules/@deepseek-ai/libreoffice-kit/lib/cli.js",
            ]
        )
    for c in candidates:
        if c and pathlib.Path(c).is_file():
            return str(pathlib.Path(c).resolve())
    return None


def _home_is_writable() -> bool:
    home = os.environ.get("HOME")
    if not home:
        return False
    hp = pathlib.Path(home)
    return hp.is_dir() and os.access(str(hp), os.W_OK)


def convert_office_isolated(
    src_path: pathlib.Path,
    out_path: pathlib.Path,
    *,
    target_format: str = "pdf",
    work_dir: pathlib.Path | None = None,
    timeout: int = 120,
) -> dict[str, Any]:
    """Convert .pptx/.ppt/.odp -> .pdf/.pptx with isolated UserInstallation while keeping HOME intact (D-C)."""
    src = src_path.resolve()
    dst = out_path.resolve()
    dst.parent.mkdir(parents=True, exist_ok=True)
    scratch_root = (work_dir or dst.parent).resolve()
    scratch_root.mkdir(parents=True, exist_ok=True)

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    node_exe = shutil.which("node")
    lokit_cli = find_libreoffice_kit_cli()

    if not soffice and not (node_exe and lokit_cli):
        return {
            "ok": False,
            "backend": None,
            "output_path": None,
            "missing_fonts": [],
            "error": "No office renderer found (soffice/libreoffice or libreoffice-kit)",
        }

    tmp_dir = pathlib.Path(tempfile.mkdtemp(prefix="lo_run_", dir=str(scratch_root)))
    profile_dir = tmp_dir / "profile"
    lo_tmp = tmp_dir / "tmp"
    out_stage = tmp_dir / "out"
    profile_dir.mkdir()
    lo_tmp.mkdir()
    out_stage.mkdir()

    try:
        # Copy to pure ASCII temp filename to protect against missing C.UTF-8 locale
        safe_ext = src.suffix.lower() if src.suffix.isascii() else ".pptx"
        ascii_in = tmp_dir / f"doc_input{safe_ext}"
        shutil.copy2(src, ascii_in)

        env = os.environ.copy()
        # NEVER overwrite HOME (preserves Linux fontconfig cache & ~/.local/share/fonts per D-C)
        if os.name == "nt":
            env["TEMP"] = str(lo_tmp)
            env["TMP"] = str(lo_tmp)
        else:
            env["SAL_USE_VCLPLUGIN"] = "svp"
            env["TMPDIR"] = str(lo_tmp)
            env.setdefault("LC_ALL", "C.UTF-8")
            if not _home_is_writable():
                xdg_cfg = tmp_dir / "xdg_cfg"
                xdg_cache = tmp_dir / "xdg_cache"
                xdg_cfg.mkdir()
                xdg_cache.mkdir()
                env["XDG_CONFIG_HOME"] = str(xdg_cfg)
                env["XDG_CACHE_HOME"] = str(xdg_cache)

        if soffice:
            cmd = [
                soffice,
                f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
                "--headless",
                "--invisible",
                "--nologo",
                "--nodefault",
                "--nolockcheck",
                "--nofirststartwizard",
                "--norestore",
                "--convert-to",
                target_format,
                "--outdir",
                str(out_stage),
                str(ascii_in),
            ]
            res = run_subprocess_safe(cmd, timeout=timeout, env=env)
            produced = out_stage / f"doc_input.{target_format}"
            if res["ok"] and produced.is_file() and produced.stat().st_size > 0:
                if dst.exists():
                    dst.unlink()
                shutil.move(str(produced), str(dst))
                return {
                    "ok": True,
                    "backend": "soffice",
                    "exe": soffice,
                    "output_path": str(dst),
                    "bytes": dst.stat().st_size,
                    "missing_fonts": [],
                    "rc": res["rc"],
                    "stderr_head": res["stderr"].strip()[:300],
                }
            # Fall through to libreoffice-kit if available
            if not (node_exe and lokit_cli):
                return {
                    "ok": False,
                    "backend": "soffice",
                    "exe": soffice,
                    "output_path": None,
                    "missing_fonts": [],
                    "rc": res["rc"],
                    "timed_out": res["timed_out"],
                    "error": res["stderr"].strip()[:300] or f"soffice exited rc={res['rc']}",
                }

        # Fallback: bundled @deepseek-ai/libreoffice-kit CLI
        produced_kit = out_stage / f"doc_input.{target_format}"
        cmd_kit = [
            str(node_exe),
            str(lokit_cli),
            "convert",
            "--input",
            str(ascii_in),
            "--output",
            str(produced_kit),
        ]
        res_kit = run_subprocess_safe(cmd_kit, timeout=timeout, env=env)
        missing_fonts: list[str] = []
        try:
            meta = json.loads(res_kit["stdout"].strip().splitlines()[-1])
            if isinstance(meta, dict) and isinstance(meta.get("missingFonts"), list):
                missing_fonts = [str(x) for x in meta["missingFonts"]]
        except (IndexError, json.JSONDecodeError):
            pass
        if res_kit["ok"] and produced_kit.is_file() and produced_kit.stat().st_size > 0:
            if dst.exists():
                dst.unlink()
            shutil.move(str(produced_kit), str(dst))
            return {
                "ok": True,
                "backend": "libreoffice-kit-cli",
                "exe": f"{node_exe} {lokit_cli}",
                "output_path": str(dst),
                "bytes": dst.stat().st_size,
                "missing_fonts": missing_fonts,
                "rc": res_kit["rc"],
                "stderr_head": res_kit["stderr"].strip()[:300],
            }
        return {
            "ok": False,
            "backend": "libreoffice-kit-cli",
            "output_path": None,
            "missing_fonts": missing_fonts,
            "rc": res_kit["rc"],
            "timed_out": res_kit["timed_out"],
            "error": (res_kit["stderr"] or res_kit["stdout"]).strip()[:300],
        }
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def discover_best_python(resources_yaml_path: pathlib.Path | None = None) -> tuple[str, dict[str, int]]:
    """Rank available Python interpreters preferring Tier-1 (pptx, lxml, openpyxl) + Tier-2."""
    cands: list[str] = [sys.executable]
    if resources_yaml_path and resources_yaml_path.is_file():
        try:
            txt = resources_yaml_path.read_text(encoding="utf-8", errors="replace")
            for m in re.findall(r"(/[A-Za-z0-9_./-]+/python[0-9.]*)", txt):
                cands.append(m)
        except OSError:
            pass
    for name in ("python3", "python"):
        w = shutil.which(name)
        if w:
            cands.append(w)
    if os.name != "nt":
        for pat in ("/opt/*/bin/python3", "/opt/*/bin/python", "/usr/local/bin/python3*"):
            cands.extend(sorted(glob.glob(pat)))

    seen: set[str] = set()
    scores: dict[str, int] = {}
    probe_code = (
        "import importlib.util as u; "
        "w={'pptx':10,'lxml':10,'openpyxl':8,'fitz':6,'PIL':5,'pdfplumber':4,'pypdf':2,'numpy':3,'matplotlib':2}; "
        "print(sum(v for k,v in w.items() if u.find_spec(k) is not None))"
    )
    best_py = sys.executable
    best_score = -1
    for c in cands:
        p = pathlib.Path(c)
        if not p.is_file():
            continue
        key = str(p.resolve())
        if key in seen:
            continue
        seen.add(key)
        if key == str(pathlib.Path(sys.executable).resolve()):
            weights = {
                "pptx": 10, "lxml": 10, "openpyxl": 8, "fitz": 6,
                "PIL": 5, "pdfplumber": 4, "pypdf": 2, "numpy": 3, "matplotlib": 2,
            }
            sc = 0
            for k, v in weights.items():
                try:
                    if importlib.util.find_spec(k) is not None:
                        sc += v
                except (ImportError, ModuleNotFoundError, ValueError):
                    pass
        else:
            r = run_subprocess_safe([key, "-B", "-c", probe_code], timeout=8)
            sc = int(r["stdout"].strip()) if r["ok"] and r["stdout"].strip().isdigit() else 0
        scores[key] = sc
        if sc > best_score:
            best_score = sc
            best_py = key
    return best_py, scores


def probe_python_packages() -> dict[str, dict[str, str | None]]:
    tier1 = ("python-pptx", "lxml", "openpyxl")
    tier2 = ("Pillow", "PyMuPDF", "pdfplumber", "pypdf", "numpy", "matplotlib")
    import_map = {
        "python-pptx": "pptx", "lxml": "lxml", "openpyxl": "openpyxl",
        "Pillow": "PIL", "PyMuPDF": "fitz", "pdfplumber": "pdfplumber",
        "pypdf": "pypdf", "numpy": "numpy", "matplotlib": "matplotlib",
    }
    out: dict[str, dict[str, str | None]] = {"tier1_required": {}, "tier2_optional": {}}
    for grp, names in (("tier1_required", tier1), ("tier2_optional", tier2)):
        for pkg in names:
            mod_name = import_map[pkg]
            try:
                spec = importlib.util.find_spec(mod_name)
            except (ImportError, ModuleNotFoundError, ValueError):
                spec = None
            if spec is None:
                out[grp][pkg] = None
                continue
            try:
                out[grp][pkg] = importlib_md.version(pkg)
            except importlib_md.PackageNotFoundError:
                out[grp][pkg] = "installed"
    return out


def probe_environment(resources_yaml_path: pathlib.Path | None = None) -> dict[str, Any]:
    tool_names = (
        "pdftotext", "pdftoppm", "pdfinfo", "pdffonts", "pdfimages",
        "tesseract", "soffice", "libreoffice", "fc-list", "fc-match",
        "xelatex", "lualatex", "pdflatex", "gs", "rsvg-convert", "inkscape", "node",
    )
    tools: dict[str, dict[str, Any]] = {}
    for name in tool_names:
        w = shutil.which(name)
        tools[name] = {"available": bool(w), "path": w}

    tess_langs: list[str] = []
    if tools["tesseract"]["available"]:
        r = run_subprocess_safe(["tesseract", "--list-langs"], timeout=10)
        if r["ok"]:
            for ln in r["stdout"].splitlines()[1:]:
                s = ln.strip()
                if s:
                    tess_langs.append(s)

    lokit = find_libreoffice_kit_cli()
    return {
        "skill_lib_version": VERSION,
        "os_name": os.name,
        "platform": sys.platform,
        "python_executable": sys.executable,
        "python_version": sys.version.split()[0],
        "python_packages": probe_python_packages(),
        "tools": tools,
        "tesseract_langs": tess_langs,
        "libreoffice_kit_cli": lokit,
        "office_renderer_available": bool(
            tools["soffice"]["available"]
            or tools["libreoffice"]["available"]
            or (tools["node"]["available"] and lokit)
        ),
        "font_discovery_available": bool(tools["fc-match"]["available"]),
        "resources_yaml_path": str(resources_yaml_path) if resources_yaml_path else None,
    }


def query_fc_match_dual(font_family: str) -> dict[str, Any]:
    """Run dual fc-match (:lang=en and :lang=zh-cn) capturing .ttc %{index}."""
    fc_match = shutil.which("fc-match")
    if not fc_match or not font_family:
        return {
            "requested": font_family,
            "status": "unavailable",
            "en": None,
            "zh_cn": None,
            "exact_match": False,
            "metric_compat": False,
            "condensed_to_regular": False,
        }

    def _one(lang: str) -> dict[str, Any] | None:
        r = run_subprocess_safe(
            [fc_match, "--format=%{family}\t%{style}\t%{file}\t%{index}\n", f"{font_family}:lang={lang}"],
            timeout=10,
        )
        if not r["ok"] or not r["stdout"].strip():
            return None
        parts = r["stdout"].strip().splitlines()[0].split("\t")
        fam = parts[0] if len(parts) > 0 else ""
        style = parts[1] if len(parts) > 1 else ""
        fpath = parts[2] if len(parts) > 2 else ""
        idx = int(parts[3]) if len(parts) > 3 and parts[3].strip().isdigit() else 0
        return {"family": fam, "style": style, "file": fpath, "index": idx}

    en_res = _one("en")
    zh_res = _one("zh-cn")
    req_low = font_family.strip().lower()
    en_fam = (en_res or {}).get("family", "").split(",")[0].strip().lower()
    zh_fam = (zh_res or {}).get("family", "").split(",")[0].strip().lower()
    exact = bool(en_fam == req_low or zh_fam == req_low)
    compat_targets = METRIC_COMPAT_MAP.get(req_low, ())
    metric_compat = exact or (en_fam in compat_targets) or (zh_fam in compat_targets)
    req_cond = bool(CONDENSED_RE.search(font_family))
    got_cond = bool(CONDENSED_RE.search((en_res or {}).get("family", "") + " " + (en_res or {}).get("style", "")))
    return {
        "requested": font_family,
        "status": "checked",
        "en": en_res,
        "zh_cn": zh_res,
        "exact_match": exact,
        "metric_compat": metric_compat,
        "condensed_to_regular": bool(req_cond and not got_cond),
    }


def discover_inputs(input_dir: pathlib.Path | None = None) -> dict[str, Any]:
    """Ordered discovery of case.json, task.md, material.json, slide-workorder.json,
    resources.yaml, PDFs, templates, starting decks, and auxiliary inputs."""
    bases: list[pathlib.Path] = []
    if input_dir is not None:
        bases.append(input_dir.resolve())
    else:
        for cand in ("/input", "/app/input", "."):
            p = pathlib.Path(cand)
            if p.is_dir():
                bases.append(p.resolve())
    primary = bases[0] if bases else pathlib.Path(".").resolve()

    def _first(cands: list[pathlib.Path]) -> pathlib.Path | None:
        for c in cands:
            if c.is_file():
                return c.resolve()
        return None

    case_json = _first([b / "case.json" for b in bases] + [pathlib.Path("/input/case.json"), pathlib.Path("./case.json")])
    task_md = _first(
        [b / "task.md" for b in bases]
        + [pathlib.Path("/input/task.md"), pathlib.Path("/app/task.md"), pathlib.Path("/app/input/task.md"), pathlib.Path("./task.md")]
    )
    material_json = _first([b / "material.json" for b in bases] + [pathlib.Path("/input/material.json")])
    workorder_json = _first(
        [b / "artifacts/slide-workorder.json" for b in bases]
        + [b / "slide-workorder.json" for b in bases]
        + [pathlib.Path("/input/artifacts/slide-workorder.json")]
    )
    resources_yaml = _first(
        [
            primary / "environment/resources.yaml",
            primary / "resources.yaml",
            pathlib.Path("/app/environment/resources.yaml"),
            pathlib.Path("/environment/resources.yaml"),
            pathlib.Path("./environment/resources.yaml"),
            pathlib.Path("/input/resources.yaml"),
        ]
    )

    pdfs: list[pathlib.Path] = []
    decks: list[pathlib.Path] = []
    aux_files: list[pathlib.Path] = []
    images: list[pathlib.Path] = []
    meta_names = {"case.json", "task.md", "material.json", "slide-workorder.json", "resources.yaml"}
    if primary.is_dir():
        for f in sorted(primary.rglob("*")):
            if not f.is_file():
                continue
            if f.name.startswith("."):
                continue
            ext = f.suffix.lower()
            if ext == ".pdf":
                pdfs.append(f.resolve())
            elif ext in PPT_TEMPLATE_EXTS:
                decks.append(f.resolve())
            elif ext in IMAGE_EXTS:
                images.append(f.resolve())
            elif ext in AUX_TEXT_EXTS and f.name not in meta_names:
                aux_files.append(f.resolve())

    # Separate template vs starting deck (prioritize canonical sibling filenames!)
    template_path: pathlib.Path | None = None
    starting_deck_path: pathlib.Path | None = None
    case_data = read_json(case_json, {}) if case_json else {}
    mat_data = read_json(material_json, {}) if material_json else {}
    wo_data = read_json(workorder_json, {}) if workorder_json else {}

    for hint_key in ("template", "template_path", "target_template", "master_template"):
        hv = (mat_data.get(hint_key) if isinstance(mat_data, dict) else None) or (
            case_data.get(hint_key) if isinstance(case_data, dict) else None
        ) or (wo_data.get(hint_key) if isinstance(wo_data, dict) else None)
        if isinstance(hv, str) and (primary / hv).is_file():
            template_path = (primary / hv).resolve()
            break
    for hint_key in ("starting_deck", "starting_deck_path", "source_deck", "input_deck"):
        hv = (mat_data.get(hint_key) if isinstance(mat_data, dict) else None) or (
            case_data.get(hint_key) if isinstance(case_data, dict) else None
        ) or (wo_data.get(hint_key) if isinstance(wo_data, dict) else None)
        if isinstance(hv, str) and (primary / hv).is_file():
            starting_deck_path = (primary / hv).resolve()
            break

    for d in decks:
        low = d.name.lower()
        if starting_deck_path is None and any(k in low for k in ("starting-deck", "starting_deck", "draft", "existing", "edit")):
            starting_deck_path = d
        elif template_path is None and (
            d.suffix.lower() in (".potx", ".potm")
            or any(k in low for k in ("target-template", "template", "master", "theme"))
        ):
            template_path = d
    for d in decks:
        if d == starting_deck_path or d == template_path:
            continue
        mode_hint = str(
            (wo_data.get("mode") if isinstance(wo_data, dict) else "")
            or (case_data.get("mode") if isinstance(case_data, dict) else "")
        ).lower()
        if mode_hint in ("edit", "adapt", "revise") and starting_deck_path is None:
            starting_deck_path = d
        elif template_path is None:
            template_path = d

    return {
        "input_dir": str(primary),
        "case_json": str(case_json) if case_json else None,
        "task_md": str(task_md) if task_md else None,
        "material_json": str(material_json) if material_json else None,
        "workorder_json": str(workorder_json) if workorder_json else None,
        "resources_yaml": str(resources_yaml) if resources_yaml else None,
        "pdfs": [str(p) for p in pdfs],
        "template": str(template_path) if template_path else None,
        "starting_deck": str(starting_deck_path) if starting_deck_path else None,
        "all_decks": [str(d) for d in decks],
        "aux_files": [str(a) for a in aux_files],
        "images": [str(im) for im in images],
    }


def _parse_markdown_contract_table(task_text: str) -> tuple[dict[str, dict[str, Any]], dict[str, str]]:
    """Extract required keys and filenames from Markdown tables in task.md (Shape 5)."""
    fields: dict[str, dict[str, Any]] = {}
    filenames: dict[str, str] = {}
    lines = task_text.splitlines()
    i = 0
    while i + 2 < len(lines):
        if "|" in lines[i] and re.match(r"^\s*\|?[\s:-]+\|[\s|:-]*$", lines[i + 1]):
            headers = [c.strip().lower() for c in lines[i].strip().strip("|").split("|")]
            is_contract_tbl = any(
                k in " ".join(headers)
                for k in ("field", "key", "artifact", "filename", "output", "\u5b57\u6bb5", "\u6587\u4ef6", "\u4ea7\u7269", "\u5185\u5bb9")
            )
            j = i + 2
            while j < len(lines) and "|" in lines[j] and lines[j].strip().startswith("|"):
                if is_contract_tbl:
                    cols = [c.strip() for c in lines[j].strip().strip("|").split("|")]
                    if cols:
                        key_match = re.search(r"`([A-Za-z0-9_.-]+)`", cols[0])
                        key_name = key_match.group(1) if key_match else re.sub(r"[^A-Za-z0-9_]+", "_", cols[0]).strip("_")
                        if key_name:
                            ftype = "any"
                            if len(cols) >= 3:
                                ftype = cols[2].strip("` ").lower() or "any"
                            fields[key_name] = {"required": True, "type": ftype, "description": cols[0]}
                        for col in cols:
                            fm = re.search(r"`?([A-Za-z0-9_\u4e00-\u9fff.-]+\.(?:pptx|pdf|json|md|txt|png))`?", col, re.I)
                            if fm:
                                fname = fm.group(1)
                                ext = pathlib.Path(fname).suffix.lower()
                                if ext == ".pptx":
                                    filenames["deck"] = fname
                                elif ext == ".pdf":
                                    filenames["pdf"] = fname
                                elif ext == ".md" and any(k in fname.lower() for k in ("script", "talk", "\u8bb2\u7a3f")):
                                    filenames["talk_script"] = fname
                                elif ext == ".json" and "result" not in fname.lower():
                                    filenames[key_name or "json_aux"] = fname
                j += 1
            i = j
            continue
        i += 1
    return fields, filenames


def resolve_output_contract(
    case_data: dict[str, Any] | None,
    task_text: str,
    workorder_data: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Resolve all 5 output_contract shapes into canonical contract_resolved.json."""
    cd = case_data if isinstance(case_data, dict) else {}
    wo = workorder_data if isinstance(workorder_data, dict) else {}
    raw = cd.get("output_contract")
    if raw is None:
        raw = wo.get("output_contract")

    shape = "default_fallback"
    fields: dict[str, dict[str, Any]] = {}
    filenames: dict[str, str] = {}
    source = "default"

    if isinstance(raw, list):
        shape = "1_flat_list"
        source = "case.json:output_contract"
        for item in raw:
            if isinstance(item, str) and item.strip():
                fields[item.strip()] = {"required": True, "type": "any", "description": ""}
    elif isinstance(raw, dict):
        source = "case.json:output_contract"
        if raw.get("type") == "object" and isinstance(raw.get("properties"), dict):
            shape = "3_json_schema"
            req_set = set(raw.get("required") or [])
            for k, spec in raw["properties"].items():
                sp = spec if isinstance(spec, dict) else {}
                fields[str(k)] = {
                    "required": (str(k) in req_set) if req_set else True,
                    "type": sp.get("type", "any"),
                    "enum": sp.get("enum"),
                    "items": sp.get("items"),
                    "description": sp.get("description", ""),
                }
        elif any(isinstance(v, dict) for v in raw.values()):
            shape = "4_nested_dict"
            if isinstance(raw.get("files"), dict):
                for fk, fv in raw["files"].items():
                    if isinstance(fv, str) and fv.strip():
                        filenames[str(fk)] = pathlib.Path(fv.strip()).name
            inner_fields = raw.get("fields") if isinstance(raw.get("fields"), dict) else raw
            for k, v in inner_fields.items():
                if k == "files" and isinstance(v, dict):
                    continue
                if isinstance(v, dict):
                    fields[str(k)] = {
                        "required": bool(v.get("required", True)),
                        "type": v.get("type", "object"),
                        "enum": v.get("enum"),
                        "description": str(v.get("description", "")),
                    }
                else:
                    fields[str(k)] = {"required": True, "type": str(v) if isinstance(v, str) else "any", "description": ""}
        else:
            shape = "2_flat_dict"
            for k, v in raw.items():
                fields[str(k)] = {"required": True, "type": "any", "description": str(v)}
    else:
        md_fields, md_files = _parse_markdown_contract_table(task_text or "")
        if md_fields or md_files:
            shape = "5_markdown_table"
            source = "task.md:markdown_table"
            fields.update(md_fields)
            filenames.update(md_files)

    # Also harvest explicit filename mentions from workorder / task_text
    if "deck" not in filenames:
        wo_out = wo.get("default_output")
        if isinstance(wo_out, str) and wo_out.lower().endswith(".pptx"):
            filenames["deck"] = pathlib.Path(wo_out).name
    if "deck" not in filenames:
        m_pptx = re.search(r"/app/output/([A-Za-z0-9_.-]+\.pptx)", task_text or "")
        filenames["deck"] = m_pptx.group(1) if m_pptx else "presentation.pptx"
    if "pdf" not in filenames:
        filenames["pdf"] = str(pathlib.Path(filenames["deck"]).with_suffix(".pdf"))

    low_all = (task_text or "").lower() + " " + json.dumps(cd, ensure_ascii=False).lower()
    talk_script_requested = ("talk_script" in filenames) or any(k in low_all for k in TALK_SCRIPT_KEYWORDS)
    if talk_script_requested and "talk_script" not in filenames:
        filenames["talk_script"] = "talk_script.md"
    notes_mandated = any(k in low_all for k in NOTES_MANDATE_KEYWORDS) and any(
        w in low_all for w in ("must", "require", "mandatory", "\u5fc5\u987b", "\u8981\u6c42")
    )

    if "case_id" not in fields:
        fields["case_id"] = {"required": True, "type": "string", "description": "Verbatim case identifier"}

    mode_raw = str(wo.get("mode") or cd.get("mode") or "").lower()
    if mode_raw in ("edit", "adapt", "revise", "modify"):
        mode = "edit"
    elif mode_raw in ("create", "new", "generate"):
        mode = "create"
    else:
        mode = "auto"

    slide_count = wo.get("target_slides") or cd.get("target_slide_count") or cd.get("slide_count")
    duration_min = wo.get("duration_min") or cd.get("duration_min")
    audience = str(wo.get("audience") or cd.get("audience") or "conference_oral")
    locked_slides = cd.get("locked_slides") or wo.get("locked_slides") or []

    status_enum = None
    if isinstance(fields.get("status"), dict) and isinstance(fields["status"].get("enum"), list):
        status_enum = [str(x) for x in fields["status"]["enum"]]

    return {
        "case_id": str(cd.get("case_id") or wo.get("case_id") or "UNKNOWN_CASE"),
        "shape": shape,
        "source": source,
        "mode": mode,
        "audience": audience,
        "target_slide_count": slide_count,
        "duration_min": duration_min,
        "locked_slides": locked_slides,
        "status_enum": status_enum,
        "required_keys": [k for k, v in fields.items() if v.get("required", True)],
        "fields": fields,
        "filenames": filenames,
        "talk_script_requested": bool(talk_script_requested),
        "notes_mandated": bool(notes_mandated),
    }


def map_case_status_to_contract(case_status: str, status_enum: list[str] | None) -> str:
    """Map canonical 5-state case_status to exact output_contract status enum."""
    default_map = {
        "complete": "success",
        "partial": "partial",
        "incomplete": "incomplete",
        "blocked": "blocked",
        "failed": "failed",
    }
    preferred = default_map.get(case_status, "failed")
    if not status_enum:
        return preferred
    if preferred in status_enum:
        return preferred
    fallback_chains = {
        "complete": ("success", "complete", "completed", "ok", "passed"),
        "partial": ("partial", "incomplete", "warning", "failed"),
        "incomplete": ("incomplete", "partial", "pending", "failed"),
        "blocked": ("blocked", "partial", "incomplete", "failed"),
        "failed": ("failed", "error", "partial"),
    }
    for cand in fallback_chains.get(case_status, ()):
        if cand in status_enum:
            return cand
    return status_enum[-1]


def default_value_for_type(field_type: str) -> Any:
    ft = (field_type or "any").lower()
    if ft in ("array", "list"):
        return []
    if ft in ("object", "dict"):
        return {}
    if ft in ("boolean", "bool"):
        return False
    if ft in ("integer", "int", "number", "float"):
        return 0
    return ""


def build_early_result_json(
    contract: dict[str, Any],
    parse_summary: dict[str, Any],
    issues_by_taxonomy: dict[str, list[dict[str, Any]]],
    document_structure: dict[str, Any],
    metadata_audit: dict[str, Any],
) -> dict[str, Any]:
    """Build Stage 1 honest incomplete result.json with strict output_contract root precedence."""
    case_status = "incomplete"
    mapped_status = map_case_status_to_contract(case_status, contract.get("status_enum"))
    result: dict[str, Any] = {"case_id": contract["case_id"]}
    mapped_keys: list[str] = ["case_id"]
    type_adaptations: list[str] = []

    fields = contract.get("fields") or {}
    for k, spec in fields.items():
        if k == "case_id":
            continue
        ft = str(spec.get("type", "any")).lower()
        if k == "status":
            result[k] = mapped_status
        elif k in ("sources", "exceptions", "uncertainty", "missing_information"):
            result[k] = [] if ft in ("any", "array", "list") else default_value_for_type(ft)
        else:
            result[k] = default_value_for_type(ft)
            if ft not in ("any", "string"):
                type_adaptations.append(f"{k}:{ft}")
        mapped_keys.append(k)

    # Layer 3 core keys written ONLY if non-conflicting with output_contract
    layer3 = {
        "status": mapped_status,
        "primary_result": {
            "deck_path": None,
            "pdf_path": None,
            "preview_dir": None,
            "slide_count": 0,
            "mode": contract.get("mode", "auto"),
            "title": document_structure.get("title", ""),
            "storyline_summary": "",
        },
        "sources": [],
        "uncertainty": ["Stage 1 ingest checkpoint only; presentation not yet built or verified."],
        "change_records": [],
        "partial_limits": ["early_stage1_checkpoint: deck generation and verification pending"],
    }
    for k, v in layer3.items():
        if k not in result:
            result[k] = v

    # Layer 4 collision-proof skill_audit namespace
    result["skill_audit"] = {
        "schema_version": SCHEMA_RESULT_V2,
        "parse": parse_summary,
        "case_status": case_status,
        "issues_by_taxonomy": {
            "missing_material": list(issues_by_taxonomy.get("missing_material", [])),
            "indeterminable": list(issues_by_taxonomy.get("indeterminable", [])),
            "execution_failed": list(issues_by_taxonomy.get("execution_failed", [])),
        },
        "missing_information": list(issues_by_taxonomy.get("missing_material", [])),
        "document_structure": document_structure,
        "input_metadata_audit": metadata_audit,
        "evidence_summary": {"total_items": 0, "tier_a_exact": 0, "tier_b_fuzzy": 0},
        "render_record_ref": None,
        "font_audit": {},
        "notes_audit": {},
        "diff_report_ref": None,
        "repro_manifest_ref": None,
        "page_gold_checklist_ref": None,
        "verification": {"tier0_opc": "pending", "tier1_blockers": [], "tier2_advisories": [], "counts": {}},
        "contract_resolution": {
            "shape": contract.get("shape"),
            "source": contract.get("source"),
            "root_keys_mapped": mapped_keys,
            "type_adaptations": type_adaptations,
        },
        "change_log": [],
    }
    return result
