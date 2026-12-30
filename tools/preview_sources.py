"""Dokumentų ZIP peržiūra PRIEŠ archyvavimą (Vytis 2026-12-30: „atlikti patikrą prieš patalpinant brokuotą failą“).

Tais pačiais žingsniais kaip update.yml (archive_sources.fetch / as_pdf, dd_sources.check / covered) atsisiunčia
viešus tinklalapius iš šaltinių sąrašo, išsaugo PDF ir pirmo puslapio PNG į aplanką. Claude kiekvieną PNG peržiūri
akimis (ar matyti dokumentas, ne langas / prisijungimas / klaida) ir tik tada archyvuoja DD.

  CHROME_PATH=/opt/pw-browsers/chromium python tools/preview_sources.py SALTINIAI.json ATVAIZDAI/
  (SALTINIAI.json – [{key,title,url,...}] arba data/dd/jobs/<id>.json)
Rodo tik tinklalapius (.html → PDF); PDF dokumentai tikrinami citatų patikra.
"""
import json
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import archive_sources as A  # noqa: E402
import dd_sources as D  # noqa: E402


def main(src, out):
    out = Path(out); out.mkdir(parents=True, exist_ok=True)
    data = json.loads(Path(src).read_text())
    sources = data["sources"] if isinstance(data, dict) else data
    bad = 0
    for s in sources:
        url = s.get("url", "")
        if s.get("note") or s.get("received") or not url.startswith("http") or any(d in url for d in A.SKIP):
            continue
        try:
            raw, ctype = A.fetch(url)
            ext = A.ext_for(url, ctype, raw)
            if ext != ".html":
                continue
            why = D.check(s, raw, ext)
            pdf, ext = A.as_pdf(url, raw, ext)
            why = why or (D.check(s, pdf, ext) or D.covered(pdf) if ext == ".pdf" else "nepavyko išsaugoti PDF")
            if ext == ".pdf":
                p = out / f"{s['key']}.pdf"; p.write_bytes(pdf)
                subprocess.run(["pdftoppm", "-png", "-r", "60", "-f", "1", "-l", "1", "-singlefile", str(p), str(out / s["key"])], check=False)
        except Exception as e:  # noqa: BLE001
            why = f"nepavyko: {e}"
        bad += bool(why)
        print(f"{s['key']}: {why or 'ok'} -> {out / (s['key'] + '.png')}", flush=True)
    print(f"Problemų: {bad}. Dabar peržiūrėk kiekvieną PNG akimis.")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
