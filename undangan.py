"""Undangan WhatsApp untuk peserta yang setuju dihubungi. Python 3.8+."""
import argparse
import getpass
import hashlib
import re
import smtplib
import sqlite3
import ssl
import time
from email.message import EmailMessage
from email.utils import formatdate, make_msgid
from html import escape
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent
HOSTS = {"gmail.com": "smtp.gmail.com", "icloud.com": "smtp.mail.me.com"}


def valid(email):
    return bool(re.fullmatch(r"[\w.+%-]+@[\w-]+(?:\.[\w-]+)+", email, re.ASCII))


def peserta(path):
    data = {}
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = workbook.worksheets[0].iter_rows(values_only=True)
        headers = [str(cell or "").strip().lower() for cell in next(rows, ())]
        if any(headers.count(key) != 1 for key in ("nama", "email")):
            raise SystemExit("Baris pertama Excel harus punya satu kolom nama dan satu kolom email.")
        nama, email = headers.index("nama"), headers.index("email")
        for number, row in enumerate(rows, start=2):
            if all(cell is None or not str(cell).strip() for cell in row):
                continue
            addr = str(row[email] or "").strip().lower()
            if not valid(addr):
                raise SystemExit(f"Periksa email di baris {number} Excel.")
            name = " ".join(str(row[nama] or "").split()) or "Bapak/Ibu"
            data.setdefault(addr, name)
    finally:
        workbook.close()
    return data


def pesan(sender, addr, name, group, link):
    msg = EmailMessage()
    msg["From"], msg["To"] = sender, addr
    msg["Date"], msg["Message-ID"] = formatdate(localtime=True), make_msgid()
    msg["Subject"] = f"Undangan Bergabung ke Grup WhatsApp {group}"
    salam = "Assalamu’alaikum warahmatullahi wabarakatuh."
    ajakan = "Kami mengundang Bapak/Ibu untuk bergabung dalam grup WhatsApp {} melalui tautan berikut."
    tujuan = ("Grup ini akan digunakan untuk koordinasi dan penyampaian informasi "
              "terkait kegiatan Mitra Statistik BPS.")
    catatan = "Apabila Bapak/Ibu telah bergabung, mohon abaikan undangan ini."
    terima_kasih = "Atas perhatian dan kerja sama Bapak/Ibu, kami ucapkan terima kasih."
    penutup = "Wassalamu’alaikum warahmatullahi wabarakatuh."
    msg.set_content("\n\n".join((
        f"Yth. {name},", salam, ajakan.format(group), link, tujuan, catatan, terima_kasih, penutup,
    )))
    url = escape(link)
    logo_id = make_msgid()
    grup = f'<strong style="color:#006da4">{escape(group)}</strong>'
    msg.add_alternative(
        f"""<!doctype html>
<html lang="id">
<head><meta name="viewport" content="width=device-width, initial-scale=1"></head>
<body style="margin:0;background:#eef7fc">
<div style="padding:20px 10px;font:16px/1.6 Arial,sans-serif;color:#24384a">
  <div style="max-width:600px;margin:auto;background:#ffffff;border:1px solid #dde6ee;border-radius:12px;overflow:hidden">
    <div style="background:#ffffff;text-align:center;padding:24px 6% 20px">
      <img src="cid:{logo_id[1:-1]}" width="80" height="62" alt="BPS" style="display:block;margin:0 auto 16px;border:0">
      <div style="font-size:12px;letter-spacing:2px;font-weight:bold;color:#006da4">UNDANGAN GRUP WHATSAPP</div>
      <h1 style="color:#005988;font-size:24px;line-height:1.3;margin:8px 0 0;overflow-wrap:anywhere">{escape(group)}</h1>
    </div>
    <table role="presentation" width="100%" cellspacing="0" cellpadding="0">
      <tr><td bgcolor="#0093dd" width="50%" height="5"></td>
          <td bgcolor="#6cb82d" width="30%"></td><td bgcolor="#ed8b19"></td></tr>
    </table>
    <div style="padding:26px 6%;overflow-wrap:anywhere">
      <p style="margin:0 0 12px"><strong>Yth. {escape(name)},</strong></p>
      <p style="margin:0 0 16px">{salam}</p>
      <p style="margin:0">{ajakan.format(grup)}</p>
      <div style="margin:22px 0;text-align:center">
        <a href="{url}" style="display:inline-block;background:#0073ac;color:#ffffff;border-radius:8px;padding:12px 20px;text-decoration:none;font-weight:bold">Gabung ke Grup WhatsApp</a>
        <div style="margin-top:10px;font-size:13px;word-break:break-all">
          <a href="{url}" style="color:#006da4">{url}</a>
        </div>
      </div>
      <p style="margin:0 0 16px">{tujuan}</p>
      <p style="margin:0 0 20px;padding:12px 16px;background:#f3f9eb;border-left:4px solid #6cb82d;font-size:14px">{catatan}</p>
      <p style="margin:0 0 12px">{terima_kasih}</p>
      <p style="margin:0">{penutup}</p>
    </div>
  </div>
</div>
</body></html>""",
        subtype="html",
    )
    msg.get_body(("html",)).add_related(
        (ROOT / "logo-bps.png").read_bytes(), maintype="image", subtype="png",
        cid=logo_id, disposition="inline",
    )
    return msg


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--tes", action="store_true", help="Kirim satu contoh ke diri sendiri")
    mode.add_argument("--kirim", action="store_true", help="Kirim ke peserta setelah konfirmasi")
    args = parser.parse_args()
    data = peserta(ROOT / "list-kandidat-head.xlsx")
    if not data:
        raise SystemExit("Daftar peserta Excel kosong.")
    sender = input("Email pengirim Gmail/iCloud: ").strip().lower()
    host = HOSTS.get(sender.split("@")[-1])
    if not host or not valid(sender):
        raise SystemExit("Gunakan alamat @gmail.com atau @icloud.com.")
    group = input("Nama grup: ").strip()
    link = input("Tautan undangan WhatsApp: ").strip().split("?")[0].rstrip("/")
    if not group or not re.fullmatch(r"https://chat\.whatsapp\.com/[A-Za-z0-9_-]+", link):
        raise SystemExit("Periksa nama grup dan tautan undangan.")
    if args.tes:
        data = {sender: "Bapak/Ibu"}
    elif args.kirim and any(a.endswith("@example.com") for a in data):
        raise SystemExit("Ganti data contoh dengan data peserta sebelum mengirim.")

    db = sqlite3.connect(ROOT / "riwayat.sqlite3")
    db.execute(
        "CREATE TABLE IF NOT EXISTS log "
        "(id TEXT PRIMARY KEY, status TEXT, email TEXT NOT NULL DEFAULT '', "
        "nama TEXT NOT NULL DEFAULT '')"
    )
    columns = {row[1] for row in db.execute("PRAGMA table_info(log)")}
    if "email" not in columns:
        db.execute("ALTER TABLE log ADD COLUMN email TEXT NOT NULL DEFAULT ''")
    if "nama" not in columns:
        db.execute("ALTER TABLE log ADD COLUMN nama TEXT NOT NULL DEFAULT ''")
    with db:
        for addr, name in data.items():
            key = hashlib.sha256(f"{link}\n{addr}".encode()).hexdigest()
            db.execute(
                "UPDATE log SET email=?, nama=? WHERE id=?",
                (addr, name, key),
            )
    todo = []
    for addr, name in data.items():
        key = hashlib.sha256(f"{link}\n{addr}".encode()).hexdigest()
        if args.tes or not db.execute("SELECT 1 FROM log WHERE id=?", (key,)).fetchone():
            todo.append((key, addr, name))
    print(f"Alamat unik {len(data)} | Belum diproses {len(todo)}")
    if not todo:
        return
    _, addr, name = todo[0]
    sample = pesan(sender, addr, name, group, link)
    print("Kepada:", addr, "\nSubjek:", sample["Subject"], "\n\n", sample.get_body(("plain",)).get_content())
    if not (args.kirim or args.tes):
        print("Pratinjau saja. Tidak ada email yang dikirim.")
        return
    if args.kirim and input(f"Kirim ke {len(todo)} peserta yang setuju dihubungi? Ketik KIRIM: ") != "KIRIM":
        return
    password = getpass.getpass("App Password: ").strip()
    if host == "smtp.gmail.com":
        password = password.replace(" ", "")
    with smtplib.SMTP(host, 587, timeout=45) as smtp:
        smtp.starttls(context=ssl.create_default_context())
        smtp.login(sender, password)
        for i, (key, addr, name) in enumerate(todo, 1):
            msg = pesan(sender, addr, name, group, link)
            if not args.tes:
                with db:
                    if not db.execute(
                        "INSERT OR IGNORE INTO log (id, status, email, nama) VALUES (?, 'periksa', ?, ?)",
                        (key, addr, name),
                    ).rowcount:
                        continue
            try:
                smtp.send_message(msg)
            except (smtplib.SMTPRecipientsRefused, smtplib.SMTPResponseException, smtplib.SMTPSenderRefused):
                with db:
                    if not args.tes:
                        db.execute("DELETE FROM log WHERE id=?", (key,))
                print("Ditolak oleh SMTP:", addr)
                raise
            except (OSError, KeyboardInterrupt):
                print("Status belum pasti:", addr, "Cek email terkirim. Alamat ini dilewati saat dijalankan ulang.")
                raise
            if not args.tes:
                with db:
                    db.execute("UPDATE log SET status='diterima' WHERE id=?", (key,))
            print(f"{i}/{len(todo)} diterima server SMTP: {addr}")
            if i < len(todo):
                time.sleep(2)


if __name__ == "__main__":
    try:
        main()
    except smtplib.SMTPAuthenticationError:
        raise SystemExit("Login gagal. Periksa alamat dan App Password.")
    except (OSError, sqlite3.Error, BadZipFile, UnicodeError) as exc:
        raise SystemExit(f"Proses berhenti. {exc}")
    except KeyboardInterrupt:
        raise SystemExit("Dibatalkan.")
