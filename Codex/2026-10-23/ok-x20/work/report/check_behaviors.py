from pathlib import Path
import json, subprocess, sys
root=Path(r'C:\Users\Sreyan\Documents\Codex\2026-10-23\ok-x20\outputs')
app=root/'Contact_Directory_Stock_Tracker.py'; data=root/'contact_stock_data.json'
def reset():
    data.unlink(missing_ok=True)
def run(label,inputs):
    p=subprocess.run([sys.executable,str(app)],input=inputs,text=True,capture_output=True,cwd=root)
    print(f'--- {label} (exit={p.returncode}) ---')
    print(p.stdout)
    if p.stderr: print('STDERR:',p.stderr)
    if p.returncode: raise SystemExit(p.returncode)
    return p.stdout
reset()
unknown=run('unknown contact','1\n3\nmissing@example.com\n0\n0\n')
assert 'Contact not found.' in unknown
reset()
negative=run('negative stock rejection','2\n4\nPEN-001\n-999\n0\n0\n')
assert 'Adjustment rejected: stock cannot become negative.' in negative
saved=json.loads(data.read_text(encoding='utf-8'))
assert saved['products']['PEN-001']['quantity']==40
reset()
first=run('persistence write','2\n4\nNOTE-010\n-3\n0\n0\n')
assert 'now has 9 units.' in first
second=run('persistence reload','2\n1\n0\n0\n')
assert 'NOTE-010     A4 Notebook' in second and '9' in second
reset()
print('Behavior checks: all three scenarios produced expected output.')
