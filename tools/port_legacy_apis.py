from pathlib import Path
import re

root = Path(__file__).resolve().parents[1] / 'MosTrainer'
for path in root.rglob('*.cs'):
    if any(part in ('bin','obj','Compatibility') for part in path.parts):
        continue
    original = path.read_text('utf-8-sig')
    text = original.replace('Math.Clamp(', 'RuntimeCompat.Clamp(').replace('Path.GetRelativePath(', 'RuntimeCompat.RelativePath(')
    text = text.replace('MathF.Pow(', '(float)Math.Pow(')
    text = text.replace('Array.Clear(', 'RuntimeCompat.Clear(')
    text = re.sub(r'\bLogicalToDeviceUnits\(', 'UiScale.Pixels(this, ', text)
    text = re.sub(r'\bDeviceDpi\b', 'UiScale.Dpi(this)', text)
    text = text.replace('private readonly TextBox _name', 'private readonly CueTextBox _name').replace('private readonly TextBox _search', 'private readonly CueTextBox _search')
    if text != original:
        path.write_text(text, encoding='utf-8')
        print(path.relative_to(root))
