from pathlib import Path

files = ["brand-deck/SKILL.md", "brand-deck/scripts/make_deck.py",
         "brand-deck/scripts/extract_colors.py", "brand-deck/scripts/to_keynote.applescript"]
head = '''# brand-deck: the whole skill in one file

Attach this file to your AI assistant and write: "Follow this file and create a presentation with my brand".

## Instructions for the assistant
1. If you can run code and have this file on disk, recreate the files with the command below instead of rewriting them by hand. Python 3, python-pptx and Pillow are required.
2. Then read `brand-deck/SKILL.md` and follow it.
3. If you cannot run code, follow the instructions in SKILL.md and tell the user that the .pptx file cannot be generated.

```bash
python3 -c 'import re,sys,pathlib
for p,body in re.findall(r"^<!-- file: (\\S+) -->\\n~~~~\\w*\\n(.*?)^~~~~$", pathlib.Path(sys.argv[1]).read_text(encoding="utf-8"), re.S|re.M):
    p=pathlib.Path(p); p.parent.mkdir(parents=True,exist_ok=True); p.write_text(body,encoding="utf-8")' brand-deck-single-file.md
```
'''
out = head
for f in files:
    body = Path(f).read_text(encoding="utf-8")
    assert "~~~~" not in body and body.endswith("\n"), f
    out += f"\n<!-- file: {f} -->\n~~~~\n{body}~~~~\n"
Path("brand-deck-single-file.md").write_text(out, encoding="utf-8")
