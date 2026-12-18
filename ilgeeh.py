"""Шинэ жилийн урилгыг Gmail-ээр илгээх.

  python ilgeeh.py               жагсаалтыг шалгаж харах (юу ч илгээхгүй)
  python ilgeeh.py --test        эхний хүний урилгыг зөвхөн ӨӨР рүүгээ илгээх
  python ilgeeh.py --send        жагсаалтын бүх хүнд илгээх
  python ilgeeh.py --send --only 36-40,45     зөвхөн эдгээр №
  python ilgeeh.py --send --skip 41,53        эдгээр №-ийг алгасах
  python ilgeeh.py --send --attending         зөвхөн "Орох эсэх" = 1 хүмүүст

App Password-ийг ажиллуулах үед асууна. Хаана ч хадгалахгүй.
Илгээсэн хүмүүс ilgeesen.csv-д бичигдэх тул дахин ажиллуулахад давхар очихгүй.
"""
import argparse, csv, difflib, getpass, html, json, re, smtplib, ssl, sys, time, zipfile
import urllib.request
import xml.etree.ElementTree as ET
from email.message import EmailMessage
from email.utils import formataddr, formatdate, make_msgid
from pathlib import Path

HERE = Path(__file__).resolve().parent
XLSX = HERE / "Шинэ жилийн урилга илгээх.xlsx"
LOG = HERE / "ilgeesen.csv"
SITE = "https://shineueshinejil.vercel.app/"
FROM_NAME = "ММЗТ-н хамт олон"
LINK_WORD = "Урилгын линк"  # Excel-ийн текст дэх линкийн байр
LINK_TEXT = '"Цөмөөхэйн шидэт үдэш" шинэ жилийн баярын урилга'  # мэйлд линктэй харагдах текст
PAUSE = 4
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
LAT = dict(zip("абвгдеёжзийклмноөпрстуүфхцчшщъыьэюя",
    "a b v g d e yo j z i i k l m n o u p r s t u u f kh ts ch sh sh i y i e yu ya".split()))


def read_xlsx():
    with zipfile.ZipFile(XLSX) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            shared = ["".join(t.text or "" for t in si.iterfind(".//m:t", NS))
                      for si in ET.fromstring(z.read("xl/sharedStrings.xml"))]
        sheet = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
    rows = []
    for r in sheet.iterfind(".//m:row", NS):
        row = {}
        for c in r.iterfind("m:c", NS):
            v = c.find("m:v", NS)
            if v is None:
                text = "".join(t.text or "" for t in c.iterfind(".//m:t", NS))
            else:
                text = shared[int(v.text)] if c.get("t") == "s" else v.text or ""
            row[re.sub(r"\d", "", c.get("r"))] = text.strip()
        rows.append(row)
    subject = body = None
    people = []
    for row in rows:
        a = row.get("A", "")
        if a.lower().startswith("subject:"):
            subject = a.split(":", 1)[1].strip()
        elif LINK_WORD in a:
            body = a
        elif "?u=" in row.get("G", ""):
            people.append({"no": int(float(a)), "name": re.sub(r"\s*/.*", "", row.get("C", "")),
                           "attends": row.get("E", "").startswith("1"), "lang": row.get("F", ""),
                           "link": row["G"], "key": row["G"].split("?u=")[1],
                           "email": row.get("H", "").strip(" ,;"), "sent": bool(row.get("D"))})
    if not (subject and body and people):
        sys.exit("Excel-ээс гарчиг, текст эсвэл нэрсийг олсонгүй.")
    return subject, body, people


def looks_wrong(p):
    """Мэйл хаяг нэртэйгээ огт төстэй биш бол True (мөр шилжсэн алдааг барина)."""
    if not p["email"].lower().endswith("@shineue.edu.mn"):
        return False
    name = p["name"].split(".", 1)[-1].lower()
    name = re.sub(r"[^a-z]", "", "".join(LAT.get(ch, ch) for ch in name))
    local = re.sub(r"[^a-z]", "", re.sub(r"\.[a-z]{1,2}$", "", p["email"].lower().split("@")[0]))
    return difflib.SequenceMatcher(None, name, local).ratio() < 0.65


def parse_numbers(text):
    out = set()
    for part in filter(None, re.split(r"[,\s]+", text or "")):
        m = re.fullmatch(r"(\d+)(?:-(\d+))?", part)
        if not m:
            sys.exit(f"№ буруу бичигдсэн: {part}")
        out.update(range(int(m[1]), int(m[2] or m[1]) + 1))
    return out


def already_sent():
    if not LOG.exists():
        return set()
    with LOG.open(encoding="utf-8-sig", newline="") as f:
        return {r["key"] for r in csv.DictReader(f)}


def check_site(people):
    """Сайт 18:00 болсон, линк бүр зөв хүнийхээ урилгыг нээдэг эсэх."""
    req = urllib.request.Request(SITE, headers={"User-Agent": "Mozilla/5.0"})
    try:
        page = urllib.request.urlopen(req, timeout=40).read().decode("utf-8")
    except OSError as e:
        sys.exit(f"Урилгын сайт нээгдсэнгүй, илгээхээ зогсоолоо: {e}")
    if "18:00 цаг" not in page or "19:00 цаг" in page:
        sys.exit("Сайт дээрх цаг 18:00 биш байна, илгээхээ зогсоолоо.")
    staff = re.search(r"^const STAFF = (\[.*?\]);", page, re.M)
    names = {s["k"]: s["n"] for s in json.loads(staff[1])}
    bad = [p for p in people if names.get(p["key"]) != p["name"]]
    if bad:
        sys.exit("Линк нь нэртэйгээ таарахгүй байна: " + ", ".join(f"№{p['no']} {p['name']}" for p in bad))


def build(p, subject, body, sender, to):
    body = re.sub(r"[ \t]+" + LINK_WORD, "\n" + LINK_WORD, body)
    msg = EmailMessage()
    msg["Subject"], msg["To"] = subject, to
    msg["From"] = formataddr((FROM_NAME, sender))
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain=sender.split("@")[1])
    msg.set_content(body.replace(LINK_WORD, f"{LINK_TEXT}: {p['link']}"))
    link = f'<a href="{html.escape(p["link"])}" style="color:#1a0dab;text-decoration:underline">{html.escape(LINK_TEXT)}</a>'
    paras = "".join(f'<div>{link if l.strip() == LINK_WORD else html.escape(l.strip())}</div>'
                    for l in body.splitlines() if l.strip())
    msg.add_alternative('<html><body><div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.5;'
                        f'color:#1c1c28;max-width:600px">{paras}</div></body></html>', subtype="html")
    return msg


def connect(sender, password):
    s = smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=60, context=ssl.create_default_context())
    s.login(sender, password)
    return s


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    mode = ap.add_mutually_exclusive_group()
    mode.add_argument("--test", action="store_true")
    mode.add_argument("--send", action="store_true")
    ap.add_argument("--only", metavar="№")
    ap.add_argument("--skip", metavar="№")
    ap.add_argument("--attending", action="store_true", help="зөвхөн оролцох (1) хүмүүс")
    a = ap.parse_args()

    subject, body, people = read_xlsx()
    only, skip, done = parse_numbers(a.only), parse_numbers(a.skip), already_sent()
    if only - {p["no"] for p in people}:
        sys.exit(f"Excel-д байхгүй №: {sorted(only - {p['no'] for p in people})}")
    todo, seen = [], set()
    print(f"Гарчиг: {subject}\n")
    if a.attending:
        print("Зөвхөн оролцох (1) хүмүүс. 0 гэж тэмдэглэсэн хүмүүст илгээхгүй.\n")
    for p in people:
        if (only and p["no"] not in only) or p["no"] in skip or (a.attending and not p["attends"]):
            continue
        why = ("өмнө илгээсэн" if p["key"] in done or p["sent"] else
               "мэйл хаяг буруу/хоосон" if not re.fullmatch(r"[\w.+-]+@[\w-]+(\.[\w-]+)+", p["email"], re.A) else
               "мэйл нэртэйгээ таарахгүй, Excel-ээ шалгана уу" if looks_wrong(p) else
               "мэйл давхардсан" if p["email"].lower() in seen else
               "англи урилга, мэйлийн англи текст алга" if p["lang"] == "English" else "")
        note = f"АЛГАСНА: {why}" if why else "" if p["attends"] else "(Excel-д 0: орохгүй гэж тэмдэглэсэн)"
        print(f"  №{p['no']:<4}{p['name']:<20}{p['email']:<36}{note}")
        if not why:
            seen.add(p["email"].lower())
            todo.append(p)
    print(f"\nИлгээх: {len(todo)} хүн")
    if not (a.test or a.send) or not todo:
        return
    check_site(todo)
    print("Сайт, линкүүд зөв байна.\n")

    sender = input("Таны Gmail хаяг: ").strip()
    if "@" not in sender:
        sys.exit("Мэйл хаяг буруу байна.")
    password = getpass.getpass("App Password (бичихэд харагдахгүй): ").replace(" ", "").replace("\xa0", "")
    try:
        smtp = connect(sender, password)
    except smtplib.SMTPAuthenticationError:
        sys.exit("Нэвтэрч чадсангүй. Энгийн нууц үг биш, 16 оронтой App Password оруулсан эсэхээ шалгана уу.")

    if a.test:
        smtp.send_message(build(todo[0], subject, body, sender, sender))
        smtp.quit()
        print(f"Туршилтын мэйл ({todo[0]['name']}-ийн урилга) зөвхөн {sender} руу очлоо.")
        return
    if input(f"{len(todo)} хүнд жинхэнээр илгээх үү? Тийм бол yes гэж бичнэ: ").strip().lower() != "yes":
        sys.exit("Цуцаллаа. Юу ч илгээгээгүй.")

    failed, new = [], not LOG.exists()
    with LOG.open("a", encoding="utf-8-sig" if new else "utf-8", newline="") as f:
        log = csv.writer(f)
        if new:
            log.writerow(["key", "no", "name", "email", "time"])
            f.flush()
        for i, p in enumerate(todo, 1):
            try:
                if smtp is None:
                    smtp = connect(sender, password)
                smtp.send_message(build(p, subject, body, sender, p["email"]))
            except (smtplib.SMTPException, OSError) as e:
                failed.append(p)
                print(f"[{i}/{len(todo)}] АЛДАА {p['name']}: {e}")
                if smtp is not None:
                    smtp.close()
                smtp = None
                if len(failed) >= 3:
                    print("Олон алдаа гарсан тул зогслоо.")
                    break
            else:
                log.writerow([p["key"], p["no"], p["name"], p["email"], time.strftime("%Y-%m-%d %H:%M:%S")])
                f.flush()
                print(f"[{i}/{len(todo)}] илгээлээ: {p['name']}")
            if i < len(todo):
                time.sleep(PAUSE)
    if smtp is not None:
        smtp.close()
    print(f"\nДууслаа. Алдаатай: {len(failed)}. Үлдсэн хүмүүст илгээх бол ижил командыг дахин ажиллуулна.")


if __name__ == "__main__":
    main()
