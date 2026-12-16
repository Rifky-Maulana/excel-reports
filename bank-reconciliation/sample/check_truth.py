"""Compare build.py's matching with the sample's truth file. Prints every disagreement."""
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
import build  # noqa: E402

out = HERE / "output" / "_check.xlsx"
s = build.run(HERE / "input", out)
out.unlink(missing_ok=True)
truth = json.loads((HERE / "truth.json").read_text(encoding="utf-8"))

bad = 0
for t, b in zip(truth["lines"], s["bank"]):
    assert t["desc"] == b["desc"], (t["desc"], b["desc"])
    if sorted(t["invoices"]) != sorted(b["invoices"]):
        bad += 1
        print(f"LINE {b['line']:>2} {b['desc'][:60]:<60} truth {t['invoices']} ({t['rule']}) got {b['invoices']} "
              f"({b['rule'] or b['category']})")
want = {"Paid": "Paid", "Paid PPh 23 cut": "Paid, PPh 23 cut"}
for i in s["invoice_status"]:
    exp = truth["invoices"].get(i["no"])
    exp = want.get(exp, exp)
    if exp != i["status"]:
        bad += 1
        print(f"INV {i['no']} truth {exp} got {i['status']}")
print("lines", len(s["bank"]), "disagreements", bad)
print("review:")
for r in s["review"]:
    print(f"  {r['line']:>2} {r['why']:<20} {r['desc'][:55]:<55} {r['todo']}")
