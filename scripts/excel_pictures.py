"""The chart pictures in a web page desktop Excel saved, one file per sheet.

    python3 -I scripts/excel_pictures.py page.htm folder

Excel draws them as it does on the screen, which its PDF does not (docs/charts.md)."""
import email
import os
import re
import sys

page, out = sys.argv[1:]
os.makedirs(out, exist_ok=True)
with open(page, "rb") as f:
    parts = {(p.get("Content-Location") or "").split("/")[-1]: p for p in email.message_from_binary_file(f).walk() if not p.is_multipart()}


def text(name):
    return parts[name].get_payload(decode=True).decode("utf-8", "replace")


main = next(n for n in parts if n.endswith(".htm") and not n.startswith("sheet"))
sheets = re.findall(r"<x:Name>(.*?)</x:Name>", text(main))
for name in parts:
    g = re.fullmatch(r"sheet(\d+)\.htm", name)
    if not g:
        continue
    for i, src in enumerate(dict.fromkeys(re.findall(r'src="?([^" >]*\.(?:png|gif|jpg))', text(name)))):
        sheet = re.sub(r"[/\\]", "_", sheets[int(g[1]) - 1])
        with open(os.path.join(out, sheet + (f"-{i + 1}" if i else "") + ".png"), "wb") as f:
            f.write(parts[src.split("/")[-1]].get_payload(decode=True))
