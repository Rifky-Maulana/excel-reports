"""Copy what the website needs to run these programs in the browser (Pyodide).

    python export_web.py <portfolio>/public/excel

Writes the Python files, the pure-Python wheels they import, the sample input and a manifest.
The website loads these as they are; never edit the copies by hand.
"""
import json
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
PY = ["common/__init__.py", "common/xlstyle.py", "stock-reorder/build.py"]
WHEELS = ["openpyxl==3.1.5", "et_xmlfile==2.0.0", "xlsxwriter==3.3.6"]


def main():
    out = Path(sys.argv[1]).resolve()
    if out.exists():
        shutil.rmtree(out)
    (out / "py").mkdir(parents=True)

    for f in PY:
        dst = out / "py" / f
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(ROOT / f, dst)

    wheels = out / "py" / "wheels"
    subprocess.run([sys.executable, "-m", "pip", "download", "--quiet", "--disable-pip-version-check", "--no-deps",
                    "--only-binary=:all:", "--python-version", "3.14", "--platform", "any", "-d", str(wheels), *WHEELS],
                   check=True)

    samples = sorted((ROOT / "stock-reorder" / "sample" / "input").glob("*.xlsx"))
    sdir = out / "stock-reorder" / "sample"
    sdir.mkdir(parents=True)
    for f in samples:
        shutil.copyfile(f, sdir / f.name)
    with zipfile.ZipFile(out / "stock-reorder" / "stock-reorder-sample.zip", "w", zipfile.ZIP_DEFLATED) as z:
        for f in samples:
            z.write(f, f"stock-reorder-sample/{f.name}")

    # The finished sample report and its summary, so the page can quote real numbers
    sys.path.insert(0, str(ROOT / "stock-reorder"))
    import build
    summary = build.run(ROOT / "stock-reorder" / "sample" / "input", out / "stock-reorder" / "stock-reorder-report-sample.xlsx")
    summary["fix_kinds"] = len(summary["fixes"])
    (out / "stock-reorder" / "summary.json").write_text(json.dumps(summary, indent=1), encoding="utf-8")

    manifest = {
        "py": PY,
        "wheels": sorted(w.name for w in wheels.glob("*.whl")),
        "samples": {"stock-reorder": [f.name for f in samples]},
    }
    (out / "manifest.json").write_text(json.dumps(manifest, indent=1), encoding="utf-8")
    print(f"Wrote {out}: {len(PY)} Python files, {len(manifest['wheels'])} wheels, {len(samples)} sample files")


if __name__ == "__main__":
    main()
