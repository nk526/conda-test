"""Throwaway test: Nuitka + conda-forge lxml + replaceable iconv.dll. No Anorah code.
`python probe.py ci` builds and tests; run without 'ci' it is the small app that gets compiled."""
import ctypes
import json
import os
import sys
from ctypes import wintypes

TEXT = "Fractions: 3/4 + 1/8 = 7/8, x², √2, ب"


def loaded_modules():
    k = ctypes.WinDLL("kernel32", use_last_error=True)
    k.GetCurrentProcess.restype = wintypes.HANDLE
    k.K32EnumProcessModules.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.HMODULE), wintypes.DWORD, ctypes.POINTER(wintypes.DWORD)]
    k.GetModuleFileNameW.argtypes = [wintypes.HMODULE, wintypes.LPWSTR, wintypes.DWORD]
    mods, needed = (wintypes.HMODULE * 1024)(), wintypes.DWORD()
    if not k.K32EnumProcessModules(k.GetCurrentProcess(), mods, ctypes.sizeof(mods), ctypes.byref(needed)):
        raise ctypes.WinError(ctypes.get_last_error())
    paths = []
    for m in mods[: needed.value // ctypes.sizeof(wintypes.HMODULE)]:
        buf = ctypes.create_unicode_buffer(32768)
        k.GetModuleFileNameW(m, buf, 32768)
        paths.append(buf.value)
    return paths


def app(out):
    import lxml
    from lxml import etree
    from docx import Document
    from pptx import Presentation
    os.makedirs(out, exist_ok=True)
    d = Document()
    d.add_heading("Test worksheet", 1)
    d.add_paragraph(TEXT)
    d.add_table(rows=2, cols=2).cell(0, 0).text = "Q1"
    d.save(os.path.join(out, "test.docx"))
    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[1])
    s.shapes.title.text = "Test slide"
    s.placeholders[1].text = TEXT
    p.save(os.path.join(out, "test.pptx"))
    xml = '<?xml version="1.0" encoding="windows-1256"?><a>\u0628</a>'.encode("cp1256")
    assert etree.fromstring(xml).text == "\u0628", "windows-1256 decoding failed"
    mods = loaded_modules()
    iconv = next((m for m in mods if os.path.basename(m).lower() == "iconv.dll"), None)
    version = None
    if iconv:
        v = ctypes.c_int.in_dll(ctypes.CDLL(iconv), "_libiconv_version").value
        version = "%d.%d" % (v >> 8, v & 255)
    result = {"lxml": lxml.__version__, "iconv_path": iconv, "iconv_version": version, "modules": mods}
    with open(os.path.join(out, "result.json"), "w", encoding="utf-8") as f:
        json.dump(result, f)


# ---------------- test driver (runs on the GitHub machine only) ----------------
def ci():
    import glob
    import re
    import shutil
    import subprocess
    import traceback
    from importlib import metadata
    from pathlib import Path

    root = Path.cwd()
    results, report = [], ["# Test results (measured on this run)", ""]
    art = root / "results"
    art.mkdir(exist_ok=True)

    def check(name, ok, detail=""):
        results.append(ok)
        report.append(f"- {'PASS' if ok else 'FAIL'}: {name} {detail}".rstrip())
        print(report[-1], flush=True)
        return ok

    def run(cmd):
        print(">", " ".join(map(str, cmd)), flush=True)
        subprocess.run(list(map(str, cmd)), check=True)

    def build(name):
        run([sys.executable, "-m", "nuitka", "--standalone", "--msvc=latest", "--assume-yes-for-downloads",
             "--experimental=force-dependencies-pefile", "--include-package=docx", "--include-package=pptx",
             "--include-package-data=docx", "--include-package-data=pptx", f"--output-dir={name}", "probe.py"])
        return root / name / "probe.dist"

    def launch(dist, label):
        # Bare PATH, so the program cannot borrow DLLs from the conda folders.
        env = dict(os.environ)
        windir = env.get("SystemRoot", r"C:\Windows")
        for key in list(env):
            if key.upper() == "PATH" or key.upper().startswith(("PYTHON", "CONDA")):
                del env[key]
        env["PATH"] = rf"{windir}\System32;{windir}"
        out = art / label
        r = subprocess.run([str(dist / "probe.exe"), str(out)], env=env, cwd=str(dist),
                           capture_output=True, text=True, errors="replace", timeout=180)
        data = json.loads((out / "result.json").read_text("utf-8")) if r.returncode == 0 else None
        return r, data

    def inside(path, folder):
        return os.path.normcase(os.path.realpath(path)).startswith(os.path.normcase(os.path.realpath(folder)) + os.sep)

    def verify_docs(label):
        from docx import Document
        from pptx import Presentation
        d = Document(str(art / label / "test.docx"))
        p = Presentation(str(art / label / "test.pptx"))
        ok = any(x.text == TEXT for x in d.paragraphs) and p.slides[0].placeholders[1].text == TEXT
        check(f"{label}: Word and PowerPoint reopen with the expected text", ok)

    def size(folder):
        return sum(f.stat().st_size for f in folder.rglob("*") if f.is_file())

    def clean(name):
        return re.sub(r"\.cp\d+-win_amd64(?=\.pyd$)", "", name.lower())

    def owners():
        table = {}
        for meta in glob.glob(os.path.join(sys.prefix, "conda-meta", "*.json")):
            m = json.loads(Path(meta).read_text("utf-8"))
            label = (f"{m['name']} {m['version']} (conda-forge)", m.get("license", "not stated"))
            for f in m.get("files", []):
                table.setdefault(clean("/".join(f.split("/")[-2:])), label)
                table.setdefault(clean(f.split("/")[-1]), label)
        for dist_ in metadata.distributions():
            meta = dist_.metadata
            label = (f"{meta['Name']} {dist_.version} (pip)",
                     meta.get("License-Expression") or (meta.get("License") or "see package").splitlines()[0][:60])
            for f in dist_.files or []:
                if f.suffix.lower() in (".pyd", ".dll"):
                    table[clean("/".join(f.parts[-2:]))] = label
        return table

    try:
        dist = build("build_conda")
        r, data = launch(dist, "original")
        if not check("compiled program runs", data is not None, r.stderr[-1500:]):
            raise RuntimeError("compiled program failed")
        verify_docs("original")
        check("lxml version is 6.2.1", data["lxml"] == "6.2.1", f"(got {data['lxml']})")
        iconv = data["iconv_path"]
        check("separate iconv.dll loaded from the compiled folder", bool(iconv) and inside(iconv, dist),
              f"(version {data['iconv_version']}, {iconv})")
        windir = os.environ.get("SystemRoot", r"C:\Windows")
        outside = [m for m in data["modules"] if not inside(m, dist) and not inside(m, windir)]
        check("no DLL loaded from outside the folder and Windows", not outside, str(outside) if outside else "")

        # Size and contents, measured before any DLL is touched.
        table, rows, total = owners(), [], size(dist)
        for f in sorted(dist.rglob("*")):
            if f.suffix.lower() in (".dll", ".pyd", ".exe"):
                rel = f.relative_to(dist).as_posix()
                two = clean("/".join(rel.split("/")[-2:]))
                pkg, lic = table.get(two) or table.get(clean(f.name)) or ("not identified", "check")
                rows.append(f"| {rel} | {f.stat().st_size:,} | {pkg} | {lic} |")

        target = dist / os.path.relpath(os.path.realpath(iconv), os.path.realpath(dist))
        original = target.read_bytes()
        other = Path(os.environ["ICONV_OTHER"]).read_bytes()
        check("replacement DLL differs from the original", original != other)
        target.write_bytes(other)
        r, data2 = launch(dist, "replaced")
        ok = data2 is not None and data2["iconv_version"] == "1.17" and inside(data2["iconv_path"], dist)
        if check("works with iconv.dll replaced by 1.17 (no rebuild)", ok, "" if ok else r.stderr[-1500:]):
            verify_docs("replaced")
        target.unlink()
        r, data3 = launch(dist, "removed")
        check("fails when iconv.dll is removed", data3 is None, f"(exit code {r.returncode})")
        target.write_bytes(original)

        report += ["", f"**Compiled folder, conda-forge lxml: {total:,} bytes ({total / 1e6:.1f} MB)**"]

        # Same program with the ordinary PyPI lxml, to measure the real difference.
        run([sys.executable, "-m", "pip", "install", "--force-reinstall", "--no-deps", "--only-binary=:all:", "lxml==6.2.1"])
        base = size(build("build_pypi"))
        report += [f"**Compiled folder, PyPI lxml: {base:,} bytes ({base / 1e6:.1f} MB)**",
                   f"**Added by conda-forge lxml: {(total - base) / 1e6:.1f} MB**", "",
                   "## Bundled program files (licences as stated by each package, not reviewed)", "",
                   "| File | Bytes | Package | Licence |", "|---|---|---|---|", *rows]
    except Exception:
        results.append(False)
        report += ["", "Test stopped early:", "```", traceback.format_exc()[-3000:], "```"]
    finally:
        text = "\n".join(report) + "\n"
        (art / "report.md").write_text(text, "utf-8")
        summary = os.environ.get("GITHUB_STEP_SUMMARY")
        if summary:
            with open(summary, "a", encoding="utf-8") as f:
                f.write(text)
    sys.exit(0 if results and all(results) else 1)


if __name__ == "__main__":
    if sys.argv[1:] == ["ci"]:
        ci()
    else:
        app(sys.argv[1] if len(sys.argv) > 1 else "output")
