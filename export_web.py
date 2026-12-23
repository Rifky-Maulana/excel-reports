"""Copy what the website needs to run these programs in the browser (Pyodide).

    python export_web.py <portfolio>/public/excel

Writes the Python files, the pure-Python wheels they import, each project's sample input (files and a zip),
the finished sample workbook with its summary, a zip of the built files of the VBA projects, and a manifest. The website loads these as they are; never
edit the copies by hand.
"""
import importlib.util
import json
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
COMMON = ["common/__init__.py", "common/xlstyle.py"]
WHEELS = ["openpyxl==3.1.5", "et_xmlfile==2.0.0", "xlsxwriter==3.3.6"]
PROJECTS = {  # folder -> sample file patterns, name of the finished sample workbook
    "stock-reorder": (["*.xlsx"], "stock-reorder-report-sample.xlsx"),
    "supplier-quotes": (["*.xlsx", "*.csv"], "supplier-comparison-sample.xlsx"),
    "product-costing": (["*.xlsx"], "product-costing-sample.xlsx"),
    "bank-reconciliation": (["*.xlsx", "*.csv"], "bank-reconciliation-sample.xlsx"),
}
DOWNLOADS = {  # VBA projects: nothing runs in the browser, the built files are offered as one zip
    "production-log": ["dist/Operator.xlsm", "dist/PPIC.xlsm", "dist/Production data.accdb"],
}


def load_build(project):
    """Each project has its own build.py: load it under its own module name."""
    spec = importlib.util.spec_from_file_location(f"build_{project.replace('-', '_')}", ROOT / project / "build.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def main():
    out = Path(sys.argv[1]).resolve()
    if out.exists():
        shutil.rmtree(out)
    (out / "py").mkdir(parents=True)
    sys.path.insert(0, str(ROOT))

    py = COMMON + [f"{p}/build.py" for p in PROJECTS]
    for f in py:
        dst = out / "py" / f
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(ROOT / f, dst)

    wheels = out / "py" / "wheels"
    subprocess.run([sys.executable, "-m", "pip", "download", "--quiet", "--disable-pip-version-check", "--no-deps",
                    "--only-binary=:all:", "--python-version", "3.14", "--platform", "any", "-d", str(wheels), *WHEELS],
                   check=True)

    samples = {}
    for project, (patterns, report) in PROJECTS.items():
        files = sorted(f for pat in patterns for f in (ROOT / project / "sample" / "input").glob(pat))
        sdir = out / project / "sample"
        sdir.mkdir(parents=True)
        for f in files:
            shutil.copyfile(f, sdir / f.name)
        with zipfile.ZipFile(out / project / f"{project}-sample.zip", "w", zipfile.ZIP_DEFLATED) as z:
            for f in files:
                z.write(f, f"{project}-sample/{f.name}")
        # the finished sample workbook and its summary, so the page can quote real numbers
        summary = load_build(project).run(ROOT / project / "sample" / "input", out / project / report, sample=True)
        summary["fix_kinds"] = len(summary.get("fixes", []))
        (out / project / "summary.json").write_text(json.dumps(summary, indent=1), encoding="utf-8")
        samples[project] = [f.name for f in files]

    for project, files in DOWNLOADS.items():
        (out / project).mkdir(parents=True)
        with zipfile.ZipFile(out / project / f"{project}-sample.zip", "w", zipfile.ZIP_DEFLATED) as z:
            for f in files:
                z.write(ROOT / project / f, f"{project}-sample/{Path(f).name}")

    manifest = {"py": py, "wheels": sorted(w.name for w in wheels.glob("*.whl")), "samples": samples}
    (out / "manifest.json").write_text(json.dumps(manifest, indent=1), encoding="utf-8")
    print(f"Wrote {out}: {len(py)} Python files, {len(manifest['wheels'])} wheels, "
          + ", ".join(f"{p} {len(s)} sample files" for p, s in samples.items()))


if __name__ == "__main__":
    main()
