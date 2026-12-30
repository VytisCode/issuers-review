"""Šaltinių paketas: kiekvienai ataskaitai atsisiunčia jos šaltinių sąrašo dokumentus (PDF, tinklapius) į vieną ZIP.

Kam: jei emitento tinklapis ateityje nebeveiks, pagrindinės ataskaitos lieka išsaugotos.
ZIP dedamas į šios saugyklos GitHub Release „sources“ (ne į git istoriją - kad saugykla neišpūstų), nemokamai.
Sąrašas, kurie paketai jau sukurti: data/sources_archive.json. Sukurtas paketas nebeperkuriamas (archyvas = to meto dokumentai);
nauja analizė (naujas reports/<emitentas>/<laikotarpis>.yaml) = naujas paketas.
Google News nuorodos neatsisiunčiamos (tik įrašomos į sąrašą). Be AI.

Naudojimas: python tools/archive_sources.py            - sukuria trūkstamus paketus ir įkelia (GitHub Actions, reikia GH_TOKEN)
            python tools/archive_sources.py --local    - tik sukuria ZIP į build/sources/ (be įkėlimo)
"""
import re
import os
import shutil
import signal
import subprocess
import tempfile
import sys
import time
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

TAG = "sources"
UA = "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36 issuers-review-archive"
MAX_BYTES = 80 * 1024 * 1024
OUT = C.ROOT / "build" / "sources"
STATE = C.DATA / "sources_archive.json"
SKIP = ("news.google.com",)


def fetch(url):
    data, ctype, _ = C.http_get(url, {"User-Agent": UA, "Accept": "*/*"}, timeout=90, max_bytes=MAX_BYTES + 1)
    if len(data) > MAX_BYTES:
        raise ValueError("per didelis (> 80 MB)")
    return data, ctype


def ext_for(url, ctype, data):
    if data[:5] == b"%PDF-" or "pdf" in ctype:
        return ".pdf"
    if "html" in ctype or data[:200].lstrip().lower().startswith((b"<!doctype html", b"<html")):
        return ".html"
    m = re.search(r"\.(xlsx|xls|docx|csv|zip|json)(?:$|\?)", url.lower())
    return "." + m.group(1) if m else ".bin"


CHROME = os.environ.get("CHROME_PATH") or next((c for c in ("google-chrome", "chromium", "chromium-browser") if shutil.which(c)), None)


# Sutikimo / sąlygų langų mygtukai (tikslus matomas tekstas). Be paspaudimo PDF kopija uždengta langu –
# Vytis 2026-12-29: iShares produkto puslapis (MVEA DD, W1) buvo nematomas po „Terms and condition“ langu.
CONSENT = ("Accept", "Accept all", "Accept All", "Accept All Cookies", "Accept all cookies", "I agree", "I Agree", "Agree", "Allow all", "OK")


def _pdf_playwright(url):
    """Puslapis per Playwright (Python paketas, naršyklė – ta pati CHROME): paspaudžia sutikimo mygtukus ir spausdina PDF.
    Nėra paketo ar nepavyko – None (tada senas būdas per Chrome komandinę eilutę)."""
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        return None
    try:
        with sync_playwright() as p:
            b = p.chromium.launch(executable_path=shutil.which(CHROME) or CHROME, args=["--no-sandbox"])
            try:
                pg = b.new_page()
                pg.goto(url, wait_until="domcontentloaded", timeout=60000)
                pg.wait_for_timeout(6000)
                for t in CONSENT:
                    try:
                        el = pg.get_by_text(t, exact=True).locator("visible=true")
                        if el.count():
                            el.first.click(timeout=3000)
                            pg.wait_for_timeout(1500)
                    except Exception:  # noqa: BLE001
                        pass
                # justETF „Check your settings“ (šalis / investuotojo tipas) – mygtukas „Save“, ne „Accept“ (Vytis 2026-12-30: visi 4 J# uždengti)
                try:
                    if pg.get_by_text("Check your settings", exact=True).locator("visible=true").count():
                        pg.get_by_role("button", name="Save", exact=True).locator("visible=true").first.click(timeout=3000)
                        pg.wait_for_timeout(1500)
                except Exception:  # noqa: BLE001
                    pass
                pg.emulate_media(media="screen")
                pdf = pg.pdf(format="A4", print_background=True)
            finally:
                b.close()
        return pdf if len(pdf) > 1000 else None
    except Exception:  # noqa: BLE001
        return None


def as_pdf(url, data, ext):
    """Tinklalapį išsaugo PDF (savininko prašymas 2026-10-23: kad dokumentas išliktų, net jei svetainė dings).
    Naudoja GitHub Actions turimą Chrome; nepavykus – paliekamas HTML."""
    if ext != ".html" or not CHROME:
        return data, ext
    pdf = _pdf_playwright(url)
    if pdf:
        return pdf, ".pdf"
    with tempfile.TemporaryDirectory() as td:
        out = Path(td) / "page.pdf"
        try:
            # atskira procesų grupė: pasibaigus laikui nužudomi ir Chrome vaikiniai procesai (kitaip darbas gali užstrigti)
            pr = subprocess.Popen([CHROME, "--headless=new", "--disable-gpu", "--no-sandbox", "--no-pdf-header-footer",
                                   "--virtual-time-budget=8000", f"--print-to-pdf={out}", url],
                                  stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, start_new_session=True)
            try:
                pr.wait(timeout=90)
            except subprocess.TimeoutExpired:
                os.killpg(pr.pid, signal.SIGKILL); pr.wait()
            if out.exists() and out.stat().st_size > 1000:
                return out.read_bytes(), ".pdf"
        except Exception:  # noqa: BLE001
            pass
    return data, ext


def safe(s, n=70):
    s = re.sub(r"[^\w\-. ]+", "", s, flags=re.UNICODE).strip().replace(" ", "_")
    return s[:n] or "doc"


def build_zip(issuer, rep):
    name = f"{issuer}_{rep['period']}_sources.zip"
    OUT.mkdir(parents=True, exist_ok=True)
    path = OUT / name
    lines = [f"{C.issuers()[issuer]['name']} – {rep['period']} (analizė {rep['analysis_date']})", f"Atsisiųsta {C.TODAY}", ""]
    ok = 0
    seen = {}
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for key, s in rep.get("sources", {}).items():
            url = (s.get("url") or "").split("#")[0]
            title = s.get("title", key)
            row = f"[{key}] {title} | {s.get('date', '')} | {url}"
            if not url or any(x in url for x in SKIP):
                lines.append(row + " | neatsisiųsta (nuoroda)")
                continue
            if url in seen:
                lines.append(row + f" | tas pats failas kaip {seen[url]}")
                continue
            try:
                data, ctype = fetch(url)
                data, ext = as_pdf(url, data, ext_for(url, ctype, data))
                fn = f"{key}_{safe(title)}{ext}"
                z.writestr(fn, data)
                seen[url] = fn
                ok += 1
                lines.append(row + f" | {fn} ({len(data) // 1024} KB)")
            except Exception as e:  # noqa: BLE001
                lines.append(row + f" | nepavyko: {str(e)[:120]}")
            time.sleep(1)
        z.writestr("00_saltiniai_sources.txt", "\n".join(lines) + "\n")
    return path, ok, len(rep.get("sources", {}))


def upload(path):
    if subprocess.run(["gh", "release", "view", TAG], capture_output=True).returncode != 0:
        subprocess.run(["gh", "release", "create", TAG, "--title", "Šaltinių paketai / Source packages",
         "--notes", "Ataskaitose naudotų viešų emitentų dokumentų kopijos (ZIP), sukurtos automatiškai. Copies of the public issuer documents used in the reports."],
                       check=True)
    subprocess.run(["gh", "release", "upload", TAG, str(path), "--clobber"], check=True)


def main():
    local = "--local" in sys.argv
    only = [a for a in sys.argv[1:] if not a.startswith("--")]
    state = C.load_json(STATE)
    repo = "VytisCode/issuers-review"
    for issuer in C.issuers():
        if only and issuer not in only:
            continue
        for rep in C.reports(issuer):
            name = f"{issuer}_{rep['period']}_sources.zip"
            if name in state and not local:
                continue
            path, ok, total = build_zip(issuer, rep)
            print(f"{name}: {ok}/{total} dokumentų, {path.stat().st_size // 1024} KB")
            if local or ok == 0:
                continue
            upload(path)
            state[name] = {"date": C.TODAY, "files": ok, "sources": total, "size_kb": path.stat().st_size // 1024,
                           "url": f"https://github.com/{repo}/releases/download/{TAG}/{name}"}
            C.save_json(STATE, state)


if __name__ == "__main__":
    main()
