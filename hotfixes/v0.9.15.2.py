"""Apply v0.9.15.2 Unicode UI font hotfix locally (no SQL/network)."""
from pathlib import Path
import re
import sys

OLD = 'v0.9.15.1'
NEW = 'v0.9.15.2'


def patch_form(text):
    design, code = text.split('Attribute VB_Name', 1)
    controls = []
    pattern = r'(?m)^   Begin VB\.(Label|TextBox|ListBox|CommandButton) (\w+)\n(.*?)^   End\n'
    def add_font(match):
        kind, name, body = match.groups()
        controls.append(name)
        if 'BeginProperty Font' in body:
            raise ValueError('Unexpected existing font block: ' + name)
        font = ('      BeginProperty Font\n'
                '         Name = "Segoe UI"\n'
                '         Size = 9\n'
                '         Charset = 0\n'
                '         Weight = 400\n'
                '         Underline = 0\n'
                '         Italic = 0\n'
                '         Strikethrough = 0\n'
                '      EndProperty\n')
        return f'   Begin VB.{kind} {name}\n{body}{font}   End\n'
    design = re.sub(pattern, add_font, design, flags=re.S)
    if len(controls) != 19:
        raise ValueError('Unexpected form controls: ' + str(controls))
    code = re.sub(r'(?m)^    \w+\.Font\.Name = "Segoe UI"\n', '', code)
    load = 'Private Sub Form_Load()\n'
    assert code.count(load) == 1
    code = code.replace(load, load + ''.join(f'    {name}.Font.Name = "Segoe UI"\n' for name in controls), 1)
    return (design + 'Attribute VB_Name' + code).replace(OLD, NEW)


def apply(root):
    project = root / 'VB6_Automation_Preview'
    if not project.is_dir(): project = root
    form = project / 'frmAutoReceiving.frm'
    names = ['frmListOfReceiving.frm', 'frmPOLive.frm', 'frmReceivingBrowseDetail.frm', 'modPOLiveRead.bas']
    originals = {p: p.read_bytes() for p in [form, *(project / n for n in names)]}
    if all(NEW.encode() in b for b in originals.values()):
        print('Already applied.'); return
    if any(OLD.encode() not in b or NEW.encode() in b for b in originals.values()):
        raise ValueError('Expected unmodified v0.9.15.1 source; no files changed.')
    changes = {}
    for path, data in originals.items():
        if path == form:
            nl = '\r\n' if b'\r\n' in data else '\n'
            updated = patch_form(data.decode('ascii').replace('\r\n', '\n')).replace('\n', nl).encode('ascii')
        else:
            updated = data.replace(OLD.encode(), NEW.encode())
        changes[path] = updated
    test = project / 'tests' / 'test_v0915_1_compile_hotfix.py'
    if test.is_file(): changes[test] = test.read_bytes().replace(OLD.encode(), NEW.encode())
    for path, data in changes.items():
        backup = path.with_name(path.name + '.bak')
        if not backup.exists(): backup.write_bytes(path.read_bytes())
        path.write_bytes(data)
    print('Font hotfix v0.9.15.2 applied. Reimport VBP in twinBASIC. No SQL writes.')

if __name__ == '__main__':
    apply(Path(sys.argv[1] if len(sys.argv) > 1 else '.'))
