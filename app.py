"""Private Minsk B2B research catalogue, not an outbound messaging service."""
import argparse
import datetime as dt
import csv
import io
import logging
import os
import re
import sqlite3
import time
import unicodedata
from pathlib import Path
from urllib.parse import urlsplit, urlunsplit

import httpx
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

LOG = logging.getLogger("b2b")
DEFAULT_OVERPASS = "https://overpass.private.coffee/api/interpreter"
VERSION = "1.1"
ATTR = "© OpenStreetMap contributors (ODbL), https://www.openstreetmap.org/copyright"
CATEGORIES = {
    "кухни": ('Кухни и мебель', [("shop", "kitchen")], "кухн|мебел|кухн|мэбл|kitchen|furniture"),
    "мебель": ('Мебель', [("shop", "furniture")], "мебел|furniture"),
    "бухгалтерия": ('Бухгалтерия', [("office", "accountant|tax_advisor")], "бухгалтер|accounting|accountant|аудит"),
    "недвижимость": ('Недвижимость', [("office", "estate_agent|property_management")], "недвижим|realt|real estate"),
    "юристы": ('Юридические компании', [("office", "lawyer|notary")], "юрист|адвокат|legal|lawyer"),
    "строительство": ('Строительство', [("office", "construction_company|architect|engineer"), ("craft", "builder")], "строител|construction"),
    "медицина": ('Медицинские центры', [("amenity", "clinic|doctors|dentist"), ("healthcare", "clinic|doctor|dentist")], "медцентр|медицин|стоматолог|clinic"),
    "автошколы": ('Автошколы', [("amenity", "driving_school")], "автошкол|driving school"),
    "образование": ('Учебные центры', [("amenity", "language_school|college|training"), ("office", "educational_institution")], "учебн|обучен|language school"),
}
MENU = [["🔎 Поиск", "📊 Статистика"], ["🏢 Компании", "📥 Excel"], ["ℹ️ Помощь"]]
HELP = """🔎 /search кухни — поиск в пределах Минска
Можно указать свою нишу: /search типография
🏢 /list — последние компании
📥 /export — вся база Excel
📊 /stats — статистика
🛠 /diagnostics — статус последнего запроса
📝 /contact ID | канал | контакт | основание — запись контакта, который предоставлен для предложения или явно принимает его
📄 /draft ID — черновик для подтверждённого канала
⛔ /block ID — больше не использовать этот контакт
Для отдельных заявок и согласованных контактов. Бот пишет только владельцу. Авторассылки нет.
Источник поиска — OSM, не полный реестр. Подтверждайте действующий статус компаний."""
def utc():
    return dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds")
def norm(text):
    return " ".join(re.sub(r"[^\w]+", " ", unicodedata.normalize("NFKC", str(text)).casefold()).split())
def website(value):
    if not value or len(value) > 400 or ";" in value:
        return ""
    try:
        value = value.strip()
        if "://" not in value:
            value = "https://" + value
        p = urlsplit(value)
        if p.scheme not in ("http", "https") or not p.hostname or p.username or p.password or "." not in p.hostname:
            return ""
        # A public homepage, not a mailto link or private messaging identifier.
        if p.hostname.lower().removeprefix("www.") in {"t.me", "telegram.me", "telegram.org", "wa.me", "viber.com", "vk.com", "instagram.com", "facebook.com"}:
            return ""
        return urlunsplit((p.scheme, p.netloc, p.path or "/", "", ""))
    except ValueError:
        return ""
def domain(value):
    return (urlsplit(value).hostname or "").removeprefix("www.").lower() if value else ""
def name_address(tags):
    name = (tags.get("name:ru") or tags.get("name") or tags.get("brand") or "").strip()
    addr = " ".join(t for t in [tags.get("addr:street", ""), tags.get("addr:housenumber", "")] if t)
    return name[:250], addr[:250]
def quote_regex(value):
    # User-provided strings are literal, never executable Overpass QL.
    return re.sub(r"[^\w\s-]", "", value, flags=re.UNICODE).strip()
def make_query(niche):
    niche = niche.strip().casefold()
    if not niche or len(niche) > 70 or not quote_regex(niche):
        raise ValueError("Укажите нишу длиной до 70 символов")
    label, tags, pattern = CATEGORIES.get(niche, (niche, [], quote_regex(niche)))
    # Minsk city (ISO code BY-HM), not surrounding Minsk Region.
    lines = ['[out:json][timeout:20];', 'area(3600059195)->.city; /* BY-HM */', "("]
    if tags:
        # Lightweight OSM POI category search. Avoid broad regex scans across every
        # feature in Minsk, which overload shared public servers.
        for key, pattern_value in tags:
            selector = f'="{pattern_value}"' if "|" not in pattern_value else f'~"^({pattern_value})$"'
            lines.append(f'node(area.city)["{key}"{selector}]["name"];')
    else:
        lines.append(f'node(area.city)["name"~"{pattern}",i][~"^(office|shop|craft|amenity|healthcare|industrial)$"~".+"];')
    lines.extend([");", "out tags 1500;"])
    return label, "\n".join(lines)
def parse_osm(data, niche_label):
    if data.get("remark"):
        raise RuntimeError("Источник вернул неполный результат, повторите позже")
    rows = []
    for element in data.get("elements", []):
        tags = element.get("tags", {})
        name, addr = name_address(tags)
        if not name or element.get("type") not in {"node", "way", "relation"} or not isinstance(element.get("id"), int):
            continue
        # Do not harvest addresses, phone numbers, personal handles or emails.
        # Contact details can be recorded only from an authorized inquiry or invitation.
        if tags.get("disused") == "yes" or tags.get("abandoned") == "yes" or tags.get("closed") == "yes":
            continue
        site = website(tags.get("website") or tags.get("contact:website") or "")
        rows.append(dict(name=name, address=addr, website=site, niche=niche_label,
                         source=f'https://www.openstreetmap.org/{element["type"]}/{element["id"]}'))
    return rows

class Catalog:
    def __init__(self, path):
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        self.db = sqlite3.connect(path)
        self.db.row_factory = sqlite3.Row
        self.db.executescript("""
        PRAGMA journal_mode=WAL;
        CREATE TABLE IF NOT EXISTS companies(
          id INTEGER PRIMARY KEY, name TEXT NOT NULL, address TEXT NOT NULL, website TEXT NOT NULL,
          source TEXT NOT NULL UNIQUE, niche TEXT NOT NULL, identity TEXT NOT NULL UNIQUE,
          discovered TEXT NOT NULL, checked TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS contacts(
          id INTEGER PRIMARY KEY, company_id INTEGER NOT NULL REFERENCES companies(id),
          channel TEXT NOT NULL, contact TEXT NOT NULL, evidence TEXT NOT NULL,
          verified TEXT NOT NULL, blocked INTEGER DEFAULT 0, UNIQUE(company_id,channel)
        );
        CREATE TABLE IF NOT EXISTS source_state(
          id INTEGER PRIMARY KEY CHECK(id=1), checked TEXT NOT NULL, status TEXT NOT NULL, pause_until TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS runs(
          niche TEXT PRIMARY KEY, checked TEXT NOT NULL, records INTEGER NOT NULL
        );
        """)
    def upsert(self, rows):
        added = 0
        with self.db:
            for row in rows:
                # Deduplicate same brand and domain; distinct locations retained without website.
                key = norm(row["name"]) + "|" + (domain(row["website"]) or norm(row["address"]) or row["source"])
                current = self.db.execute("SELECT id FROM companies WHERE source=? OR identity=?",(row["source"], key)).fetchone()
                if current:
                    self.db.execute("UPDATE companies SET checked=? WHERE id=?", (utc(), current["id"]))
                    continue
                self.db.execute("INSERT INTO companies(name,address,website,source,niche,identity,discovered,checked) VALUES(?,?,?,?,?,?,?,?)",
                                (row["name"],row["address"],row["website"],row["source"],row["niche"],key,utc(),utc()))
                added += 1
        return added
    def companies(self, limit=None):
        q = "SELECT * FROM companies ORDER BY id DESC"
        return self.db.execute(q + (" LIMIT ?" if limit is not None else ""), (limit,) if limit is not None else ()).fetchall()
    def stats(self):
        return dict(self.db.execute("SELECT COUNT(*) AS total, COUNT(NULLIF(website,'')) AS websites FROM companies").fetchone()) | {
            "contacts": self.db.execute("SELECT COUNT(*) FROM contacts WHERE blocked=0").fetchone()[0],
            "blocked": self.db.execute("SELECT COUNT(*) FROM contacts WHERE blocked=1").fetchone()[0]
        }
    def contact(self, company_id, channel, contact, evidence):
        channel = channel.strip().lower()
        contact, evidence = contact.strip(), evidence.strip()
        if channel not in ("email", "telegram"):
            raise ValueError("Канал: email или telegram")
        if not (5 <= len(contact) <= 254) or not (18 <= len(evidence) <= 700):
            raise ValueError("Требуется контакт и конкретное основание: запрос, приглашение или согласие")
        if channel == "email" and not re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", contact):
            raise ValueError("Некорректный email")
        if channel == "telegram" and not re.fullmatch(r"(?:@|https://t\.me/)[A-Za-z0-9_]{5,32}", contact):
            raise ValueError("Некорректный Telegram")
        if not self.db.execute("SELECT 1 FROM companies WHERE id=?", (company_id,)).fetchone():
            raise ValueError("Компания не найдена")
        old = self.db.execute("SELECT blocked FROM contacts WHERE company_id=? AND blocked=1", (company_id,)).fetchone()
        if old and old[0]:
            raise ValueError("Контакт заблокирован: не использовать повторно")
        with self.db:
            self.db.execute("""INSERT INTO contacts(company_id,channel,contact,evidence,verified) VALUES(?,?,?,?,?)
             ON CONFLICT(company_id,channel) DO UPDATE SET contact=excluded.contact,
             evidence=excluded.evidence, verified=excluded.verified""", (company_id,channel,contact,evidence,utc()))
    def block(self, company_id):
        with self.db:
            cur = self.db.execute("UPDATE contacts SET blocked=1 WHERE company_id=?", (company_id,))
        return cur.rowcount > 0
    def draft(self, company_id):
        row = self.db.execute("SELECT companies.name, contacts.channel, contacts.contact FROM companies JOIN contacts ON companies.id=contacts.company_id WHERE companies.id=? AND contacts.blocked=0", (company_id,)).fetchone()
        if not row:
            raise ValueError("Нет подтверждённого контакта")
        return (f"Черновик для {row['name']} ({row['channel']}):\n\n"
                "Добрый день! Суперзаправка, Минск. Предлагаем обслуживание офисных лазерных принтеров: "
                "заправка картриджей с выездом мастера, диагностика и проверка печати. "
                "Если удобно, пришлите модели принтеров и количество картриджей — подготовим индивидуальные условия.\n\n"
                "https://superzapravka.by/\n\nПроверьте текст и отправьте только по запросу или согласию адресата.")
    def export(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Компании Минска"
        rows = self.companies()
        header = ["ID","Компания","Ниша","Адрес","Сайт","Источник","Дата получения","Дата последней проверки"]
        ws.append(header)
        for r in rows:
            ws.append([r[k] for k in ("id","name","niche","address","website","source","discovered","checked")])
        contacts = wb.create_sheet("Подтверждённые контакты")
        contacts.append(["ID компании","Название","Канал","Контакт","Основание","Дата","Заблокирован"])
        for r in self.db.execute("SELECT contacts.*,companies.name FROM contacts JOIN companies ON contacts.company_id=companies.id"):
            contacts.append([r[k] for k in ("company_id","name","channel","contact","evidence","verified","blocked")])
        info = wb.create_sheet("Источники")
        info.append(["Источник", "Условия"])
        info.append(["OSM", ATTR])
        info.append(["Покрытие", "Не полный список. Данные могут быть неполными или устаревшими."])
        info.append(["Контакты", "Только вручную подтверждённые приглашения / запросы / согласия."])
        for s in wb:
            s.freeze_panes = "A2"
            s.auto_filter.ref = s.dimensions
            for cell in s[1]:
                cell.fill = PatternFill("solid", fgColor="27323C")
                cell.font = Font(color="FFFFFF",bold=True)
            for row in s.iter_rows(min_row=2):
                for cell in row:
                    # Prevent Excel formula injection from third-party text.
                    if isinstance(cell.value, str):
                        cell.data_type = "s"
                    cell.alignment = Alignment(vertical="top",wrap_text=True)
            for col in s.columns:
                width = min(65, max(14, max(len(str(c.value or "")) for c in col)+2))
                s.column_dimensions[get_column_letter(col[0].column)].width = width
        out = io.BytesIO()
        wb.save(out)
        return out.getvalue()
    def search(self, niche, endpoint, session=None):
        label, query = make_query(niche)
        key = norm(niche)
        old = self.db.execute("SELECT checked,records FROM runs WHERE niche=?", (key,)).fetchone()
        if old and (dt.datetime.now(dt.timezone.utc) - dt.datetime.fromisoformat(old["checked"])).total_seconds() < 3600:
            return old["records"], 0, True
        state = self.db.execute("SELECT * FROM source_state WHERE id=1").fetchone()
        if state and dt.datetime.now(dt.timezone.utc) < dt.datetime.fromisoformat(state["pause_until"]):
            raise ValueError("Новый поиск пока на паузе. /diagnostics покажет причину.")
        self.source_state("Запрос начат", 60)
        s = session or httpx
        try:
            response = s.post(endpoint, data={"data":query}, timeout=httpx.Timeout(35.0, connect=10.0),
                              follow_redirects=True, headers={"User-Agent":"SuperZapravka-B2B-Research/1.1 (https://superzapravka.by/)"})
            response.raise_for_status()
            payload = response.json()
            if not isinstance(payload, dict) or not isinstance(payload.get("elements"), list):
                raise RuntimeError("Неверный формат ответа OSM")
            rows = parse_osm(payload, label)
        except httpx.HTTPStatusError as exc:
            status = exc.response.status_code
            reason = {400:"ошибка запроса", 403:"доступ ограничен", 406:"ограничение ресурса",
                      429:"лимит запросов", 502:"ошибка шлюза", 503:"источник недоступен", 504:"источник перегружен / тайм-аут"}.get(status,"ошибка HTTP")
            # Honour Retry-After, never switch providers to dodge a limit.
            pause = 300 if status in (403,406,429) else 90
            retry_after = exc.response.headers.get("Retry-After","")
            if retry_after.isdigit():
                pause=max(pause,int(retry_after))
            elif retry_after:
                from email.utils import parsedate_to_datetime
                try:
                    pause=max(pause,int((parsedate_to_datetime(retry_after)-dt.datetime.now(dt.timezone.utc)).total_seconds()))
                except (TypeError, ValueError):
                    pass
            msg = f"OSM HTTP {status}: {reason}. Повтор не ранее чем через {pause} сек."
            self.source_state(msg,pause)
            LOG.warning("OSM HTTP %d: %s",status,reason)
            raise ValueError(msg) from None
        except httpx.TimeoutException:
            msg="OSM: превышено время ожидания ответа. Повтор через 90 сек."
            self.source_state(msg,90)
            LOG.warning("OSM request timeout")
            raise ValueError(msg) from None
        except httpx.RequestError as exc:
            msg=f"OSM: ошибка соединения ({type(exc).__name__}). Повтор через 90 сек."
            self.source_state(msg,90)
            LOG.warning("OSM connection failure: %s",type(exc).__name__)
            raise ValueError(msg) from None
        except (ValueError, RuntimeError):
            msg="OSM: неполный либо некорректный ответ. Повтор через 90 сек."
            self.source_state(msg,90)
            LOG.warning("OSM malformed or partial response")
            raise ValueError(msg) from None
        added = self.upsert(rows)
        with self.db:
            self.db.execute("INSERT INTO runs VALUES(?,?,?) ON CONFLICT(niche) DO UPDATE SET checked=excluded.checked,records=excluded.records",(key,utc(),len(rows)))
        self.source_state(f"Успех: {len(rows)} объектов, {added} новых",30)
        LOG.info("OSM query succeeded: %d objects, %d new",len(rows),added)
        return len(rows), added, False
    def source_state(self, status, wait):
        deadline=(dt.datetime.now(dt.timezone.utc)+dt.timedelta(seconds=wait)).isoformat(timespec="seconds")
        with self.db:
            self.db.execute("INSERT INTO source_state VALUES(1,?,?,?) ON CONFLICT(id) DO UPDATE SET checked=excluded.checked,status=excluded.status,pause_until=excluded.pause_until",(utc(),status,deadline))
    def diagnostics(self):
        row=self.db.execute("SELECT * FROM source_state WHERE id=1").fetchone()
        if not row:
            return "Запросов к OSM ещё не было."
        return f"{row['status']}\nВремя UTC: {row['checked']}\nПауза до UTC: {row['pause_until']}"

class Bot:
    def __init__(self, catalog, token, owner, endpoint, session=None):
        if not re.fullmatch(r"\d+:[A-Za-z0-9_-]{20,}",token) or owner <= 0:
            raise ValueError("Укажите новый TELEGRAM_BOT_TOKEN и числовой TELEGRAM_ADMIN_ID")
        self.db, self.token, self.owner, self.endpoint = catalog,token,owner,endpoint
        self.session = session or httpx.Client()
        self.waiting = False
    def api(self, method, payload=None, files=None, timeout=35):
        url = f"https://api.telegram.org/bot{self.token}/{method}"
        try:
            response = self.session.post(url, data=payload if files else None, json=payload if not files else None, files=files, timeout=timeout)
            if not response.is_success or not response.json().get("ok"):
                raise RuntimeError("Telegram API error")
            return response.json()["result"]
        except Exception:
            # Request exception strings may contain bot credentials in URL.
            raise RuntimeError("Telegram API request failed") from None
    def reply(self,text):
        return self.api("sendMessage",{"chat_id":self.owner,"text":text[:4050],"link_preview_options":{"is_disabled":True},
             "reply_markup":{"keyboard":MENU,"resize_keyboard":True}})
    def export(self):
        self.api("sendDocument",{"chat_id":self.owner,"caption":"SuperZapravka • Компании Минска • "+ATTR},
                 files={"document":("SuperZapravka-Minsk.xlsx",self.db.export(),"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")})
    def handle(self, update):
        m = update.get("message",{})
        if m.get("chat",{}).get("type") != "private" or m.get("chat",{}).get("id") != self.owner or m.get("from",{}).get("id") != self.owner:
            return
        text=(m.get("text") or "").strip()
        if not text:
            return
        try:
            if text in ("/start","/help","ℹ️ Помощь"):
                self.waiting=False
                return self.reply(f"🏢 SuperZapravka B2B • Минск • v{VERSION}\n\n"+HELP)
            if text == "🔎 Поиск":
                self.waiting=True
                return self.reply("Введи нишу, например «кухни».\nГотовые категории: "+", ".join(CATEGORIES))
            if text.startswith("/search ") or (self.waiting and not text.startswith("/") and not text in sum(MENU,[])):
                self.waiting=False
                niche=text[8:].strip() if text.startswith("/search ") else text
                self.reply(f"🔎 Ищу компании: {niche[:70]}.")
                total,new,cached=self.db.search(niche,self.endpoint,self.session)
                return self.reply(f"✅ Получено объектов: {total}\nНовых в базе: {new}\n"+("Использован недавний результат.\n" if cached else "")+"Открой 📥 Excel.\n"+ATTR)
            if text == "/diagnostics":
                self.waiting=False
                return self.reply(f"🛠 v{VERSION}\n"+self.db.diagnostics())
            if text in ("/list","🏢 Компании"):
                self.waiting=False
                rows=self.db.companies(10)
                return self.reply("\n\n".join(f"#{r['id']} · {r['name']}\n{r['website'] or r['source']}" for r in rows) if rows else "База пока пуста. Начни поиск.")
            if text in ("/stats","📊 Статистика"):
                self.waiting=False
                s=self.db.stats()
                return self.reply(f"📊 Всего компаний: {s['total']}\nСайт найден: {s['websites']}\nПодтверждённых контактов: {s['contacts']}\nЗаблокировано: {s['blocked']}")
            if text in ("/export","📥 Excel"):
                self.waiting=False
                return self.export()
            if text.startswith("/contact "):
                n,ch,c,e=[x.strip() for x in text[9:].split("|",3)]
                self.db.contact(int(n),ch,c,e)
                return self.reply("✅ Контакт записан. Автоотправки нет.")
            if text.startswith("/block "):
                return self.reply("Контакт заблокирован." if self.db.block(int(text[7:])) else "Контакт не найден.")
            if text.startswith("/draft "):
                return self.reply(self.db.draft(int(text[7:])))
            return self.reply(HELP)
        except ValueError as e:
            return self.reply("⚠️ "+str(e)[:300])
        except Exception:
            LOG.warning("Command failed (credentials not logged)")
            return self.reply("⚠️ Запрос не завершён. Возможно, источник временно недоступен; повтори позже.")
    def poll(self):
        offset=0
        while True:
            try:
                updates=self.api("getUpdates",{"offset":offset,"timeout":25,"allowed_updates":["message"]})
                for u in updates:
                    offset=max(offset,u["update_id"]+1)
                    self.handle(u)
            except Exception:
                LOG.warning("Polling temporarily unavailable; retry in 15s")
                time.sleep(15)

def main():
    parser=argparse.ArgumentParser(description="SuperZapravka B2B research")
    parser.add_argument("command",choices=["bot","search","export","stats","import"])
    parser.add_argument("argument",nargs="?")
    args=parser.parse_args()
    db=Catalog(Path(os.getenv("DATA_DIR","data"))/"catalog.sqlite")
    url=os.getenv("OVERPASS_URL",DEFAULT_OVERPASS)
    if args.command=="bot":
        Bot(db,os.getenv("TELEGRAM_BOT_TOKEN",""),int(os.getenv("TELEGRAM_ADMIN_ID","0")),url).poll()
    elif args.command=="search":
        if not args.argument:
            parser.error("Укажите нишу")
        print(db.search(args.argument,url), ATTR)
    elif args.command=="import":
        if not args.argument:
            parser.error("Укажите CSV из разрешённого источника")
        with open(args.argument, encoding="utf-8-sig", newline="") as f:
            rows=[]
            for raw in csv.DictReader(f):
                name=(raw.get("name") or "").strip()
                source=website(raw.get("source") or "")
                if not name or not source:
                    continue
                rows.append(dict(name=name[:250], address=(raw.get("address") or "")[:250],
                                 website=website(raw.get("website") or ""), source=source,
                                 niche=(raw.get("niche") or "")[:100]))
        print("Добавлено:",db.upsert(rows))
    elif args.command=="export":
        dest=Path(args.argument or "SuperZapravka-Minsk.xlsx")
        dest.write_bytes(db.export())
        print(dest)
    else:
        print(db.stats())
if __name__=="__main__":
    logging.basicConfig(level=logging.INFO,format="%(asctime)s %(levelname)s %(message)s")
    logging.getLogger("httpx").setLevel(logging.WARNING)
    logging.getLogger("httpcore").setLevel(logging.WARNING)
    main()
