"""Apply v0.9.15.1 to a local extracted v0.9.15 source tree. No SQL or network access."""
from pathlib import Path
import re
import sys

root = Path(sys.argv[1] if len(sys.argv) > 1 else ".")
project = root / "VB6_Automation_Preview"
if not project.is_dir():
    project = root
form = project / "frmAutoReceiving.frm"
old = form.read_bytes()
if b"v0.9.15.1" in old and b"mPOIds(i) = AutoPOId" in old:
    print("Hotfix already applied.")
    sys.exit(0)
new, count = re.subn(rb"\bmId\b", b"mPOIds", old)
if count != 4 or b"mPOIds(i) = AutoPOId(Draft.OrderNo)" not in new:
    sys.exit("Unexpected source version; no files changed.")
names = ["frmListOfReceiving.frm", "frmPOLive.frm", "frmReceivingBrowseDetail.frm", "modPOLiveRead.bas"]
changes = {form: new.replace(b"v0.9.15", b"v0.9.15.1")}
for name in names:
    path = project / name
    data = path.read_bytes()
    if b"v0.9.15" not in data or b"v0.9.15.1" in data:
        sys.exit("Unexpected source version: " + name)
    changes[path] = data.replace(b"v0.9.15", b"v0.9.15.1")
test = project / "tests" / "test_v0915_auto_receiving.py"
if test.is_file():
    changes[test] = test.read_bytes().replace(b"mId(", b"mPOIds(")
for path, data in changes.items():
    backup = path.with_name(path.name + ".bak")
    if not backup.exists():
        backup.write_bytes(path.read_bytes())
    path.write_bytes(data)
print("Hotfix v0.9.15.1 applied. Reimport the VBP or rename mId in the saved twinproj. No SQL writes.")
