#!/usr/bin/env python3
from __future__ import annotations

import argparse
import contextlib
import json
import os
import re
import shutil
import smtplib
import ssl
import sys
import time
from dataclasses import dataclass
from datetime import datetime, timedelta
from email.message import EmailMessage
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


COMPANY_COL = "Marka Ismi"
PERSON_COL = "Kisi Ismi"
EMAIL_COLS = ("E-Mail", "E-Mail 2")
SENT_COL = "Gönderildi"
MANUAL_COL = "Manuel Kontrol"
ERROR_COL = "Hata"
SENT_AT_COL = "Gönderim Zamanı"
SENDER_COL = "Gönderen Hesap"

TRUTHY_SENT_VALUES = {"true", "evet", "gönderildi", "gonderildi", "1", "✓", "x", "yes"}
# Gönderildi konvansiyonu: 1 = başarılı, 0 = başarısız (tekrar denenir). Bu değerler "gönderilmedi".
FALSY_SENT_VALUES = {"0", "0.0", "false", "hayır", "hayir", "no"}
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")

# e-mail.txt sadece email:şifre içerir; SMTP host/port bilinen domainden türetilir
PROVIDER_SMTP = {
    "gmail.com": ("smtp.gmail.com", 587, "starttls"),
    "googlemail.com": ("smtp.gmail.com", 587, "starttls"),
    "outlook.com": ("smtp-mail.outlook.com", 587, "starttls"),
    "hotmail.com": ("smtp-mail.outlook.com", 587, "starttls"),
    "office365.com": ("smtp.office365.com", 587, "starttls"),
    "yandex.com": ("smtp.yandex.com", 465, "ssl"),
    "yandex.com.tr": ("smtp.yandex.com", 465, "ssl"),
}


def normalize_email(value: str) -> str:
    return value.strip().lower()


def email_domain(value: str) -> str:
    value = normalize_email(value)
    return value.split("@", 1)[1] if "@" in value else ""


def load_blocklist() -> set[str]:
    """Opt-out / olumsuz yanıt veren adres + domainler. Satır: tam adres veya @domain."""
    path = os.getenv("BLOCKLIST_FILE", "/data/email-otomasyon/automation/blocklist.txt").strip()
    blocked: set[str] = set()
    p = Path(path)
    if not p.exists():
        return blocked
    for line in p.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        blocked.add(normalize_email(line))
    return blocked


def is_blocked(email: str, blocklist: set[str]) -> bool:
    e = normalize_email(email)
    if e in blocklist:
        return True
    dom = email_domain(e)
    return bool(dom) and (dom in blocklist or f"@{dom}" in blocklist)


@dataclass(frozen=True)
class Sender:
    label: str
    host: str
    port: int
    security: str
    username: str
    password: str
    from_email: str
    from_name: str
    daily_limit: int


def now_iso() -> str:
    return datetime.now().isoformat(timespec="seconds")


def env_bool(name: str, default: bool = False) -> bool:
    value = os.getenv(name)
    if value is None:
        return default
    return value.strip().lower() in {"1", "true", "yes", "evet", "on"}


def get_paths() -> tuple[Path, Path]:
    xlsx_path = Path(os.getenv("XLSX_PATH", "/data/email-otomasyon/2026-06-15_web-recon.xlsx"))
    log_dir = Path(os.getenv("LOG_DIR", "/data/email-automation-logs"))
    log_dir.mkdir(parents=True, exist_ok=True)
    return xlsx_path, log_dir


def log_event(log_dir: Path, event: dict[str, Any]) -> None:
    event = {"ts": now_iso(), **event}
    with (log_dir / "email_outreach.jsonl").open("a", encoding="utf-8") as fh:
        fh.write(json.dumps(event, ensure_ascii=False) + "\n")


@contextlib.contextmanager
def simple_file_lock(lock_path: Path, timeout: float = 1.0, stale_after: float = 3600.0):
    start = time.time()
    fd: int | None = None
    while True:
        try:
            fd = os.open(str(lock_path), os.O_CREAT | os.O_EXCL | os.O_RDWR)
            os.write(fd, str(os.getpid()).encode("utf-8"))
            break
        except FileExistsError:
            try:
                age = time.time() - lock_path.stat().st_mtime
                if age > stale_after:
                    lock_path.unlink(missing_ok=True)
                    continue
            except FileNotFoundError:
                continue
            if time.time() - start >= timeout:
                raise TimeoutError(f"Lock alınamadı: {lock_path}")
            time.sleep(0.1)

    try:
        yield
    finally:
        if fd is not None:
            os.close(fd)
        lock_path.unlink(missing_ok=True)


def load_senders_from_file() -> list[Sender]:
    """e-mail.txt: her satır `email:şifre`. SMTP host/port domainden türetilir veya
    SMTP_DEFAULT_HOST/PORT/SECURITY ile zorlanır."""
    path = os.getenv("EMAIL_FILE", "/data/email-otomasyon/e-mail.txt").strip()
    p = Path(path)
    if not p.exists():
        return []

    default_limit = int(os.getenv("DAILY_LIMIT_PER_SENDER", "20"))
    from_name = os.getenv("SENDER_FROM_NAME", "Your Name").strip()
    force_host = os.getenv("SMTP_DEFAULT_HOST", "").strip()
    force_port = os.getenv("SMTP_DEFAULT_PORT", "").strip()
    force_sec = os.getenv("SMTP_DEFAULT_SECURITY", "").strip().lower()

    senders: list[Sender] = []
    seen: set[str] = set()
    for raw in p.read_text(encoding="utf-8").splitlines():
        line = raw.strip().lstrip("\ufeff")
        if not line or line.startswith("#") or ":" not in line:
            continue
        email, password = line.split(":", 1)
        email = email.strip()
        password = password.strip()
        if not email or not password or not valid_email(email):
            continue
        key = normalize_email(email)
        if key in seen:
            continue
        seen.add(key)

        dom = email_domain(email)
        host, port, sec = PROVIDER_SMTP.get(dom, ("", 587, "starttls"))
        if force_host:
            host = force_host
        if force_port:
            port = int(force_port)
        if force_sec:
            sec = force_sec
        if not host:
            host = f"smtp.{dom}"  # son çare tahmin; gerekirse SMTP_DEFAULT_HOST ile zorla

        senders.append(
            Sender(
                label=email,
                host=host,
                port=int(port),
                security=sec,
                username=email,
                password=password,
                from_email=email,
                from_name=from_name,
                daily_limit=default_limit,
            )
        )
    return senders


def load_senders() -> list[Sender]:
    file_senders = load_senders_from_file()
    if file_senders:
        return file_senders

    default_limit = int(os.getenv("DAILY_LIMIT_PER_SENDER", "20"))
    senders: list[Sender] = []
    for idx in range(1, 6):
        host = os.getenv(f"SMTP_{idx}_HOST", "").strip()
        username = os.getenv(f"SMTP_{idx}_USERNAME", "").strip()
        password = os.getenv(f"SMTP_{idx}_PASSWORD", "").strip()
        from_email = os.getenv(f"SMTP_{idx}_FROM_EMAIL", username).strip()
        if not host or not username or not password or "change-me" in password:
            continue

        senders.append(
            Sender(
                label=os.getenv(f"SMTP_{idx}_LABEL", f"account_{idx}").strip() or f"account_{idx}",
                host=host,
                port=int(os.getenv(f"SMTP_{idx}_PORT", "587")),
                security=os.getenv(f"SMTP_{idx}_SECURITY", "starttls").strip().lower(),
                username=username,
                password=password,
                from_email=from_email,
                from_name=os.getenv(f"SMTP_{idx}_FROM_NAME", "Your Name").strip(),
                daily_limit=int(os.getenv(f"SMTP_{idx}_DAILY_LIMIT", str(default_limit))),
            )
        )
    return senders


def today_send_counts(log_dir: Path) -> dict[str, int]:
    counts: dict[str, int] = {}
    log_path = log_dir / "email_outreach.jsonl"
    if not log_path.exists():
        return counts

    today = datetime.now().date().isoformat()
    with log_path.open("r", encoding="utf-8") as fh:
        for line in fh:
            try:
                item = json.loads(line)
            except json.JSONDecodeError:
                continue
            if not str(item.get("ts", "")).startswith(today):
                continue
            if item.get("event") != "sent":
                continue
            sender = str(item.get("sender", "")).strip()
            if sender:
                counts[sender] = counts.get(sender, 0) + 1
    return counts


def _iter_sent_events(log_dir: Path):
    log_path = log_dir / "email_outreach.jsonl"
    if not log_path.exists():
        return
    with log_path.open("r", encoding="utf-8") as fh:
        for line in fh:
            try:
                item = json.loads(line)
            except json.JSONDecodeError:
                continue
            if item.get("event") == "sent":
                yield item


def sender_pin_map(log_dir: Path) -> dict[str, str]:
    """Sender rule 3: bir alıcıya hangi hesaptan gönderildiyse iletişim o hesaptan devam eder."""
    pins: dict[str, str] = {}
    for item in _iter_sent_events(log_dir):
        email = normalize_email(str(item.get("email", "")))
        sender = str(item.get("sender", "")).strip()
        if email and sender:
            pins[email] = sender
    return pins


def recently_emailed(log_dir: Path) -> tuple[set[str], set[str]]:
    """Rule 8/9: daha önce e-posta atılan tüm adresler + cooldown penceresindeki şirketler."""
    cooldown_h = float(os.getenv("COMPANY_COOLDOWN_HOURS", "168"))  # varsayılan 7 gün
    cutoff = datetime.now() - timedelta(hours=cooldown_h)
    sent_emails: set[str] = set()
    recent_companies: set[str] = set()
    for item in _iter_sent_events(log_dir):
        email = normalize_email(str(item.get("email", "")))
        if email:
            sent_emails.add(email)
        company = str(item.get("company", "")).strip().lower()
        ts = str(item.get("ts", ""))
        if company and ts:
            try:
                if datetime.fromisoformat(ts) >= cutoff:
                    recent_companies.add(company)
            except ValueError:
                recent_companies.add(company)
    return sent_emails, recent_companies


def choose_sender(senders: list[Sender], log_dir: Path, pinned_label: str | None = None) -> Sender | None:
    counts = today_send_counts(log_dir)
    available = [sender for sender in senders if counts.get(sender.label, 0) < sender.daily_limit]
    if not available:
        return None
    if pinned_label:
        for sender in available:
            if sender.label == pinned_label:
                return sender  # pinli hesap limit altındaysa onu kullan
    return sorted(available, key=lambda sender: (counts.get(sender.label, 0), sender.label))[0]


def normalize_header(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def header_map(ws) -> dict[str, int]:
    headers = {}
    for col_idx, cell in enumerate(ws[1], start=1):
        name = normalize_header(cell.value)
        if name:
            headers[name] = col_idx
    return headers


def ensure_column(ws, headers: dict[str, int], name: str) -> int:
    if name in headers:
        return headers[name]
    col_idx = ws.max_column + 1
    ws.cell(row=1, column=col_idx, value=name)
    headers[name] = col_idx
    return col_idx


def cell_text(ws, row: int, col: int | None) -> str:
    if not col:
        return ""
    value = ws.cell(row=row, column=col).value
    return str(value).strip() if value is not None else ""


def is_marked(value: Any) -> bool:
    if value is None:
        return False
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value != 0  # 1 = gönderildi, 0 = başarısız (tekrar denenir)
    text = str(value).strip()
    if not text:
        return False
    if text.lower() in FALSY_SENT_VALUES:
        return False  # "0"/"false" vb. = gönderilmedi
    return True  # truthy işaret veya herhangi boş olmayan değer = gönderildi


def clean_person_name(value: str) -> str:
    value = re.sub(r"\s*\([^)]*\)", "", value).strip()
    return re.sub(r"\s+", " ", value)


def valid_email(value: str) -> bool:
    return bool(EMAIL_RE.match(value.strip()))


def pick_email(ws, row: int, headers: dict[str, int]) -> str:
    for col_name in EMAIL_COLS:
        email = cell_text(ws, row, headers.get(col_name))
        if email and valid_email(email):
            return email
    return ""


def backup_once_per_day(xlsx_path: Path, log_dir: Path) -> None:
    if not env_bool("CREATE_BACKUP_ON_WRITE", True):
        return
    backup_dir = log_dir / "backups"
    backup_dir.mkdir(parents=True, exist_ok=True)
    backup_path = backup_dir / f"{xlsx_path.stem}-{datetime.now().date().isoformat()}.xlsx"
    if not backup_path.exists():
        shutil.copy2(xlsx_path, backup_path)


def build_email(company: str, person: str) -> tuple[str, str]:
    subject = f"{company} için yapay zeka ve otomasyon çözümleri"
    name = clean_person_name(person)
    optout = ""
    if env_bool("ADD_OPTOUT_LINE", True):
        optout = (
            "\n\nBu e-postanın sizin için uygun olmadığını düşünüyorsanız kısa bir yanıtla "
            "bildirmeniz yeterlidir; tekrar iletişim kurmayız."
        )

    body = f"""Merhabalar {name},

Example Studio olarak; yapay zeka otomasyonları, bireysel asistanlar, kuruma özgü yapay zekalar, içerik otomasyonu ve n8n çalışma akışları gibi alanlarda şirketlerin operasyonel verimliliğini artırmaya yönelik çözümler geliştiriyoruz.

{company} için de özellikle süreç otomasyonu, içerik üretimi veya yapay zeka destekli iş akışları tarafında fayda sağlayabilecek bazı kullanım alanları olabileceğini düşündüm.

İngiltere ve Türkiye pazarında aktif olarak faaliyet gösteriyoruz. Hizmetlerimize dair detayları dilerseniz paylaşabilirim.

Süreçlerle ilgili herhangi bir sorunuz olursa bu e-posta üzerinden bize dilediğiniz zaman ulaşabilirsiniz. Dilerseniz aşağıdaki bağlantı üzerinden kısa bir tanışma toplantısı da planlayabilirsiniz:

https://calendly.com/your-handle/30min

Saygılarımla,

Your Name
Example Studio
+90 5XX XXX XX XX
+44 7XXX XXX XXX{optout}"""
    return subject, body


def send_email(sender: Sender, to_email: str, subject: str, body: str) -> None:
    message = EmailMessage()
    message["Subject"] = subject
    message["From"] = f"{sender.from_name} <{sender.from_email}>"
    message["To"] = to_email
    message["Reply-To"] = sender.from_email
    message.set_content(body)

    attachment_path = os.getenv("ATTACHMENT_PATH", "").strip()
    if attachment_path:
        path = Path(attachment_path)
        if path.exists() and path.is_file():
            message.add_attachment(
                path.read_bytes(),
                maintype="application",
                subtype="octet-stream",
                filename=path.name,
            )

    if env_bool("DRY_RUN", True):
        return

    if sender.security == "ssl":
        context = ssl.create_default_context()
        with smtplib.SMTP_SSL(sender.host, sender.port, context=context, timeout=30) as smtp:
            smtp.login(sender.username, sender.password)
            smtp.send_message(message)
        return

    with smtplib.SMTP(sender.host, sender.port, timeout=30) as smtp:
        smtp.ehlo()
        if sender.security in {"starttls", "tls"}:
            smtp.starttls(context=ssl.create_default_context())
            smtp.ehlo()
        smtp.login(sender.username, sender.password)
        smtp.send_message(message)


def mark_manual(ws, row: int, headers: dict[str, int], reason: str) -> None:
    manual_col = ensure_column(ws, headers, MANUAL_COL)
    error_col = ensure_column(ws, headers, ERROR_COL)
    ws.cell(row=row, column=manual_col, value=True)
    ws.cell(row=row, column=error_col, value=reason)


def find_candidate(
    ws,
    headers: dict[str, int],
    blocklist: set[str] | None = None,
    sent_emails: set[str] | None = None,
    recent_companies: set[str] | None = None,
) -> tuple[int, dict[str, str]] | None:
    required = [COMPANY_COL, PERSON_COL, SENT_COL]
    missing = [name for name in required if name not in headers]
    if missing:
        raise RuntimeError(f"Eksik zorunlu sütun(lar): {', '.join(missing)}")

    blocklist = blocklist or set()
    sent_emails = set(sent_emails or set())
    recent_companies = recent_companies or set()

    manual_col = headers.get(MANUAL_COL)
    sent_col = headers[SENT_COL]
    company_col = headers[COMPANY_COL]
    person_col = headers[PERSON_COL]

    # Rule 8: sheet'te zaten gönderilmiş satırların e-postalarını da dedup setine ekle
    for r in range(2, ws.max_row + 1):
        if is_marked(ws.cell(row=r, column=sent_col).value):
            e = pick_email(ws, r, headers)
            if e:
                sent_emails.add(normalize_email(e))

    for row in range(2, ws.max_row + 1):
        if is_marked(ws.cell(row=row, column=sent_col).value):
            continue
        if manual_col and is_marked(ws.cell(row=row, column=manual_col).value):
            continue

        company = cell_text(ws, row, company_col)
        person = cell_text(ws, row, person_col)
        email = pick_email(ws, row, headers)

        if not company:
            mark_manual(ws, row, headers, "Şirket adı boş")
            continue
        if not person:
            mark_manual(ws, row, headers, "Kişi ismi boş")
            continue
        if not email:
            mark_manual(ws, row, headers, "Geçerli e-posta bulunamadı")
            continue

        # Rule 10 + compliance 4/5: opt-out / olumsuz yanıt -> engelleme listesi
        if is_blocked(email, blocklist):
            mark_manual(ws, row, headers, "Engelleme listesinde (opt-out)")
            continue
        # Rule 8: aynı e-posta adresine daha önce gönderim yapıldı
        if normalize_email(email) in sent_emails:
            mark_manual(ws, row, headers, "Bu e-posta adresine daha önce gönderildi")
            continue
        # Rule 9: aynı şirkete cooldown penceresinde tekrar gönderme (geçici, işaretleme yok)
        if company.strip().lower() in recent_companies:
            continue

        subject, body = build_email(company, person)
        return row, {
            "company": company,
            "person": clean_person_name(person),
            "email": email,
            "subject": subject,
            "body": body,
        }
    return None


def run_once() -> dict[str, Any]:
    xlsx_path, log_dir = get_paths()
    if not xlsx_path.exists():
        raise FileNotFoundError(f"Excel dosyası bulunamadı: {xlsx_path}")

    dry_run = env_bool("DRY_RUN", True)
    senders = load_senders()
    if not senders and not dry_run:
        raise RuntimeError("Geçerli SMTP hesabı bulunamadı. .env dosyasını doldurun.")

    blocklist = load_blocklist()
    sent_emails, recent_companies = recently_emailed(log_dir)
    pins = sender_pin_map(log_dir)

    lock_path = log_dir / "email_outreach.lock"
    with simple_file_lock(lock_path, timeout=1):
        workbook = load_workbook(xlsx_path)
        ws = workbook.active
        headers = header_map(ws)
        ensure_column(ws, headers, MANUAL_COL)
        ensure_column(ws, headers, ERROR_COL)
        ensure_column(ws, headers, SENT_AT_COL)
        ensure_column(ws, headers, SENDER_COL)

        candidate = find_candidate(ws, headers, blocklist, sent_emails, recent_companies)
        if candidate is None:
            backup_once_per_day(xlsx_path, log_dir)
            workbook.save(xlsx_path)
            workbook.close()
            log_event(log_dir, {"event": "idle", "reason": "Uygun satır kalmadı"})
            return {"ok": True, "action": "idle", "reason": "Uygun satır kalmadı"}

        row, item = candidate
        if dry_run:
            workbook.close()
            log_event(
                log_dir,
                {
                    "event": "dry_run",
                    "row": row,
                    "email": item["email"],
                    "company": item["company"],
                    "person": item["person"],
                    "subject": item["subject"],
                },
            )
            return {
                "ok": True,
                "action": "dry_run",
                "row": row,
                "email": item["email"],
                "company": item["company"],
                "person": item["person"],
                "note": "DRY_RUN=true olduğu için e-posta gönderilmedi ve Excel işaretlenmedi.",
            }

        sender = choose_sender(senders, log_dir, pins.get(normalize_email(item["email"])))
        if sender is None:
            workbook.close()
            log_event(log_dir, {"event": "idle", "reason": "Günlük gönderim limitleri doldu"})
            return {"ok": True, "action": "idle", "reason": "Günlük gönderim limitleri doldu"}

        try:
            send_email(sender, item["email"], item["subject"], item["body"])
        except Exception as exc:
            headers = header_map(ws)
            ensure_column(ws, headers, ERROR_COL)
            # Başarısız: Gönderildi=0 (is_marked False -> sonraki cycle tekrar denenir)
            ws.cell(row=row, column=headers[SENT_COL], value=0)
            ws.cell(row=row, column=headers[ERROR_COL], value=f"Gönderim hatası: {exc}")
            backup_once_per_day(xlsx_path, log_dir)
            workbook.save(xlsx_path)
            workbook.close()
            log_event(
                log_dir,
                {
                    "event": "send_error",
                    "row": row,
                    "email": item["email"],
                    "company": item["company"],
                    "sender": sender.label,
                    "error": str(exc),
                },
            )
            raise

        headers = header_map(ws)
        # Başarılı: Gönderildi=1
        ws.cell(row=row, column=headers[SENT_COL], value=1)
        ws.cell(row=row, column=headers[SENT_AT_COL], value=now_iso())
        ws.cell(row=row, column=headers[SENDER_COL], value=sender.label)
        ws.cell(row=row, column=headers[ERROR_COL], value="")
        backup_once_per_day(xlsx_path, log_dir)
        workbook.save(xlsx_path)
        workbook.close()

        log_event(
            log_dir,
                {
                    "event": "sent",
                    "row": row,
                    "email": item["email"],
                    "company": item["company"],
                    "person": item["person"],
                    "sender": sender.label,
                "subject": item["subject"],
            },
        )
        return {
            "ok": True,
            "action": "sent",
            "row": row,
            "email": item["email"],
            "company": item["company"],
            "person": item["person"],
            "sender": sender.label,
        }


def stats() -> dict[str, Any]:
    xlsx_path, log_dir = get_paths()
    # normal mod: read_only mevcut olmayan bos satirlari sayar (max_row sismesi)
    workbook = load_workbook(xlsx_path, data_only=True)
    ws = workbook.active
    headers = header_map(ws)
    sent_col = headers.get(SENT_COL)
    manual_col = headers.get(MANUAL_COL)
    company_col = headers.get(COMPANY_COL)
    sent = 0
    manual = 0
    pending = 0
    total_rows = 0
    for row in range(2, ws.max_row + 1):
        # gercek veri satiri = sirket adi dolu (bos kuyruk satirlarini atla)
        if company_col and not cell_text(ws, row, company_col):
            continue
        total_rows += 1
        if sent_col and is_marked(ws.cell(row=row, column=sent_col).value):
            sent += 1
        elif manual_col and is_marked(ws.cell(row=row, column=manual_col).value):
            manual += 1
        else:
            pending += 1
    workbook.close()
    return {
        "ok": True,
        "xlsx_path": str(xlsx_path),
        "rows": total_rows,
        "sent": sent,
        "manual_control": manual,
        "pending": pending,
        "today_send_counts": today_send_counts(log_dir),
        "dry_run": env_bool("DRY_RUN", True),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="n8n Excel tabanlı B2B e-posta otomasyonu")
    parser.add_argument("command", choices=["run-once", "stats"])
    args = parser.parse_args()

    try:
        result = run_once() if args.command == "run-once" else stats()
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0
    except Exception as exc:
        xlsx_path, log_dir = get_paths()
        log_event(log_dir, {"event": "fatal_error", "error": str(exc), "xlsx_path": str(xlsx_path)})
        print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
