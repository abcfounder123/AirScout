import io
import re
import time
from datetime import datetime, time as dt_time, timedelta, timezone
from typing import Callable, Dict, List, Optional, Tuple
from urllib.parse import parse_qs, urlparse

import openpyxl
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment, Font, PatternFill

MM_TZ = timezone(timedelta(hours=6, minutes=30))
MM_DIGITS = str.maketrans("၀၁၂၃၄၅၆၇၈၉", "0123456789")

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    )
}

AIRCRAFT_PATTERNS = [
    (r"su[\s\-]*30", "SU-30 SME"),
    (r"yak[\s\-]*130", "Yak-130"),
    (r"ftc[\s\-]*2000g?", "FTC-2000G"),
    (r"mig[\s\-]*29", "MiG-29"),
    (r"jf[\s\-]*17m?", "JF-17M"),
    (r"k[\s\-]*8w?", "K-8W"),
    (r"f[\s\-]*7m?", "F-7M"),
    (r"\ba[\s\-]*5\b", "A-5"),
    (r"l[\s\-]*410(?:\s*uvp[\s\-]*e20)?", "L-410 UVP-E20"),
    (r"beech[\s\-]*1900d?", "Beech-1900D"),
    (r"fokker[\s\-]*70", "Fokker-70"),
    (r"atr[\s\-]*72", "ATR-72"),
    (r"atr[\s\-]*42", "ATR-42"),
    (r"y[\s\-]*12", "Y-12"),
    (r"y[\s\-]*8", "Y-8"),
    (r"mi[\s\-]*35p?", "Mi-35P"),
    (r"mi[\s\-]*17", "Mi-17"),
    (r"mi[\s\-]*2\b", "Mi-2"),
    (r"bell[\s\-]*206", "Bell-206"),
    (r"ka[\s\-]*28", "Ka-28"),
    (r"gyrocopter|gyro|ဂျိုင်ရို", "Gyrocopter"),
    (r"paramotor|ပါရာမော်တာ|စက်တပ်လေထီး", "Paramotor"),
    (r"suicide\s*drone|sucide\s*drone|အသေခံဒရုန်း|drone|ဒရုန်း", "Drone"),
    (r"jet\s*fighter|ဂျက်တိုက်လေယာဉ်|ဂျက်ဖိုက်တာ|တိုက်လေယာဉ်", "Jet Fighter"),
    (r"transport\s*helicopter|သယ်ယူပို့ဆောင်ရေး\s*ရဟတ်ယာဉ်|ရဟတ်ယာဉ်", "Transport Helicopter"),
    (r"transport\s*aircraft|သယ်ယူပို့ဆောင်ရေး\s*လေယာဉ်", "Transport Aircraft"),
]

BASE_ALIASES = [
    ("မောင်းကုန်း သကြားစက်", ["မောင်းကုန်း သကြားစက်", "မောင်းကုန်းသကြားစက်"]),
    ("မုံရွာလေဆိပ်", ["မုံရွာလေဆိပ်", "မုံရွာ"]),
    ("တံတားဦး", ["တံတားဦး", "တံတားဦး"]),
    ("ရှမ်းတဲ", ["ရှမ်းတဲ", "မိတ္ထီလာ"]),
    ("မကွေး", ["မကွေး"]),
    ("နေပြည်တော်", ["နေပြည်တော်", "အေလာ"]),
    ("မှော်ဘီ", ["မှော်ဘီ"]),
    ("ဟုမ္မလင်း", ["ဟုမ္မလင်း"]),
    ("နမခ", ["နမခ"]),
    ("ညောင်ဦး", ["ညောင်ဦး", "ညောင်ဦး"]),
    ("တတက(၁၃)", ["တတက(၁၃)", "တတက (၁၃)", "တတက ၁၃", "တတက(13)", "တတက 13"]),
    ("တကရ(၆၀၀၆)", ["တကရ(၆၀၀၆)", "တကရ (၆၀၀၆)", "တကရ ၆၀၀၆", "တကရ(6006)", "တကရ 6006"]),
    ("တောင်ငူ", ["တောင်ငူ"]),
    ("ကလေး", ["ကလေး"]),
    ("ပုသိမ်", ["ပုသိမ်"]),
    ("မင်္ဂလာဒုံ", ["မင်္ဂလာဒုံ"]),
    ("မြိတ်", ["မြိတ်"]),
    ("တပ်မ(၁၀၁)", ["တပ်မ(၁၀၁)", "တပ်မ (၁၀၁)", "တပ်မ ၁၀၁", "တပ်မ(101)"]),
    ("ခမရ(၁၂၀)", ["ခမရ(၁၂၀)", "ခမရ (၁၂၀)", "ခမရ ၁၂၀", "ခမရ(120)"]),
    ("စခတ(၈)", ["စခတ(၈)", "စခတ (၈)", "စခတ ၈", "စခတ(8)"]),
    ("မြစ်ကြီးနား", ["မြစ်ကြီးနား"]),
    ("အနီးစခန်း", ["အနီးစခန်း"]),
    ("ထပရ(၉၃၄)", ["ထပရ(၉၃၄)", "ထပရ ၉၃၄", "ထပရ(934)"]),
    ("ကပစ(၂၄)", ["ကပစ(၂၄)", "ကပစ ၂၄", "ကပစ(24)"]),
    ("ခလရ(၄၂)", ["ခလရ(၄၂)", "ခလရ ၄၂", "ခလရ(42)"]),
    ("တပ်မ(၃၃)", ["တပ်မ(၃၃)", "တပ်မ ၃၃", "တပ်မ(33)"]),
    ("မော်လမြိုင်", ["မော်လမြိုင်"]),
    ("ခမရ(၃၆၈)", ["ခမရ(၃၆၈)", "ခမရ ၃၆၈", "ခမရ(368)"]),
    ("ခလရ(၈၉)", ["ခလရ(၈၉)", "ခလရ ၈၉", "ခလရ(89)"]),
    ("လပခ", ["လပခ"]),
    ("ကပစ(၂၂)", ["ကပစ(၂၂)", "ကပစ ၂၂", "ကပစ(22)"]),
    ("ကပစ(၁၂)", ["ကပစ(၁၂)", "ကပစ ၁၂", "ကပစ(12)"]),
    ("ပူတာအို", ["ပူတာအို"]),
]

DIRECTIONS = [
    "အနောက်မြောက်",
    "အနောက်တောင်",
    "အရှေ့မြောက်",
    "အရှေ့တောင်",
    "မြောက်",
    "တောင်",
    "အရှေ့",
    "အနောက်",
]


def clean_channel_name(raw: str) -> str:
    """https://t.me/earorg, @earorg, earorg စသည်တို့မှ channel username သီးသန့်ထုတ်ခြင်း"""
    s = (raw or "").strip()
    s = re.sub(r"^https?://(t\.me|telegram\.me)/(s/)?", "", s, flags=re.I)
    return s.lstrip("@").split("/")[0].split("?")[0].strip()


def clean_before_id(raw: str) -> Optional[int]:
    """Post ID နံပါတ် သို့မဟုတ် Post Link (https://t.me/earorg/4520) မှ ID ထုတ်ခြင်း"""
    s = str(raw or "").strip()
    if not s:
        return None
    m = re.search(r"(\d+)\s*$", s.split("?")[0].rstrip("/"))
    return int(m.group(1)) if m else None


def clean_filename(raw: str, default_name: str = "EAR_Export.xlsx") -> str:
    """Excel ဖိုင်အမည်ကို စနစ်တကျ စစ်ဆေးပြီး .xlsx ဖြည့်ပေးခြင်း"""
    s = re.sub(r'[\\/:*?"<>|]+', "_", (raw or "").strip())
    if not s:
        s = default_name
    if not s.lower().endswith(".xlsx"):
        s += ".xlsx"
    return s


class EARMessageParser:
    """Telegram စာသားများကို EAR Excel column များအတိုင်း ခွဲထုတ်ပေးသော parser"""

    @staticmethod
    def normalize_digits(text: str) -> str:
        return text.translate(MM_DIGITS)

    @classmethod
    def extract_aircraft(cls, text: str) -> str:
        lower = cls.normalize_digits(text).lower()
        for pattern, label in AIRCRAFT_PATTERNS:
            if re.search(pattern, lower):
                return label
        return ""

    @classmethod
    def extract_event_time(cls, text: str) -> Optional[dt_time]:
        norm = cls.normalize_digits(text)
        m = re.search(
            r"(နံနက်|မနက်|နေ့လယ်|မွန်းလွဲ|ညနေ|ည)?\s*(\d{1,2})\s*[:：.]\s*(\d{2})\s*(am|pm|AM|PM)?",
            norm,
        )
        if not m:
            return None

        period_mm, hh_str, mm_str, ampm = m.groups()
        hh, mm = int(hh_str), int(mm_str)
        if not (0 <= hh <= 23 and 0 <= mm <= 59):
            return None

        if ampm:
            ampm_l = ampm.lower()
            if ampm_l == "pm" and hh < 12:
                hh += 12
            elif ampm_l == "am" and hh == 12:
                hh = 0
        elif period_mm:
            if period_mm in ("နေ့လယ်", "မွန်းလွဲ", "ညနေ") and 1 <= hh <= 11:
                hh += 12
            elif period_mm == "ည":
                if 6 <= hh <= 11:
                    hh += 12
                elif hh == 12:
                    hh = 0
            elif period_mm in ("နံနက်", "မနက်") and hh == 12:
                hh = 0

        return dt_time(hh, mm)

    @classmethod
    def find_all_bases(cls, text: str) -> List[Tuple[int, str, str]]:
        norm = cls.normalize_digits(text)
        found = []
        seen = set()
        for canonical, aliases in BASE_ALIASES:
            for alias in aliases:
                a_norm = cls.normalize_digits(alias)
                idx = norm.find(a_norm)
                if idx != -1 and canonical not in seen:
                    found.append((idx, canonical, a_norm))
                    seen.add(canonical)
                    break
        found.sort(key=lambda x: x[0])
        return found

    @staticmethod
    def extract_direction(text: str, event_type: str) -> str:
        cleaned = re.sub(
            r"(?:အရှေ့|အနောက်|မြောက်|တောင်){1,2}(?:ခြမ်း|ပိုင်း|ဘက်ခြမ်း)",
            "",
            text,
        )
        for d in DIRECTIONS:
            if re.search(rf"{d}\s*(?:အရပ်|ဘက်)?(?:သို့|မှ|ဦးတည်)", cleaned):
                return f"{d}အရပ်မှဆင်းသက်" if event_type == "arrival" else f"{d}အရပ်သို့ပျံ"

        if event_type == "passing" and any(k in cleaned for k in ("ပျံဝဲ", "ဝဲပျံ", "ဝဲနေ")):
            return "ပျံဝဲ"

        for d in DIRECTIONS:
            if d in cleaned:
                return f"{d}အရပ်မှဆင်းသက်" if event_type == "arrival" else f"{d}အရပ်သို့ပျံ"

        if any(k in cleaned for k in ("ပျံဝဲ", "ဝဲပျံ", "ဝဲနေ")):
            return "ပျံဝဲ"
        return ""

    @staticmethod
    def extract_flying_place(text: str) -> str:
        m = re.search(
            r"([က-အ\u102b-\u103f]+(?:နယ်|မြို့နယ်|မြို့)(?:\s*(?:အရှေ့|အနောက်|မြောက်|တောင်){1,2}(?:ခြမ်း|ပိုင်း))?)",
            text,
        )
        return m.group(1).strip() if m else ""

    @classmethod
    def extract_remark(cls, text: str, extra_notes: Optional[List[str]] = None) -> str:
        remarks = list(extra_notes) if extra_notes else []
        norm = cls.normalize_digits(text)
        if re.search(r"suicide\s*drone|sucide\s*drone|အသေခံဒရုန်း", norm, re.I):
            remarks.append("Suicide Drone")
        qty_m = re.search(r"\(?(\d+)\)?\s*စီး", norm)
        if qty_m:
            remarks.append(f"({qty_m.group(1)})စီး")
        return " ".join(remarks).strip()

    @classmethod
    def parse(cls, text: str, sent_dt_mm: datetime, link: str = "") -> Dict:
        aircraft = cls.extract_aircraft(text)
        event_time = cls.extract_event_time(text)
        bases = cls.find_all_bases(text)
        extra_notes = []

        is_arrival = any(k in text for k in ("ဆင်းသက်", "ပြန်ဆင်း", "ဆင်းသွား"))
        has_passing_cue = any(k in text for k in ("ဖြတ်", "ပျံဝဲ", "ဝဲနေ", "ဝဲပျံ", "ပေါ်မှ", "နယ်"))
        is_departure = any(k in text for k in ("ပျံတက်", "တက်သွား", "ထွက်ခွာ", "လေတပ်မှ", "လေဆိပ်မှ"))

        row = {
            "Date": sent_dt_mm.date(),
            "Aircraft": aircraft,
            "Departure Base": "",
            "Departure Time": None,
            "Direction_Dep": "",
            "Passing (From Base)": "",
            "Flying Place": "",
            "Passing Time": None,
            "Direction_Pass": "",
            "Arrival Base": "",
            "Arrival Time": None,
            "Direction(From)": "",
            "Remark": "",
            "Message Sent Time (MMT)": sent_dt_mm.strftime("%Y-%m-%d %H:%M:%S"),
            "Raw Message": text,
            "Message Link": link,
            "_event_type": "passing",
        }

        if is_arrival:
            row["_event_type"] = "arrival"
            arrival_base = bases[-1][1] if bases else ""
            if len(bases) >= 2:
                norm = cls.normalize_digits(text)
                for _, canonical, matched in bases:
                    if re.search(rf"{re.escape(matched)}(?:လေတပ်|လေဆိပ်)?(?:သို့|တွင်|မှာ)", norm):
                        arrival_base = canonical
                        break
                for _, canonical, _ in bases:
                    if canonical != arrival_base:
                        extra_notes.append(f"{canonical}လေတပ်တက်")
            row["Arrival Base"] = arrival_base
            row["Arrival Time"] = event_time
            row["Direction(From)"] = cls.extract_direction(text, "arrival")

        elif has_passing_cue and not (
            is_departure and not any(k in text for k in ("ဖြတ်", "ပျံဝဲ", "ဝဲနေ", "ဝဲပျံ", "တက် "))
        ):
            row["_event_type"] = "passing"
            row["Passing (From Base)"] = bases[0][1] if bases else ""
            row["Flying Place"] = cls.extract_flying_place(text)
            row["Passing Time"] = event_time
            row["Direction_Pass"] = cls.extract_direction(text, "passing")

        elif is_departure:
            row["_event_type"] = "departure"
            row["Departure Base"] = bases[0][1] if bases else ""
            row["Departure Time"] = event_time
            row["Direction_Dep"] = cls.extract_direction(text, "departure")

        else:
            row["_event_type"] = "passing"
            row["Passing (From Base)"] = bases[0][1] if bases else ""
            row["Flying Place"] = cls.extract_flying_place(text)
            row["Passing Time"] = event_time
            row["Direction_Pass"] = cls.extract_direction(text, "passing")

        row["Remark"] = cls.extract_remark(text, extra_notes)
        return row


class TelegramWebScraper:
    """Public Telegram Web Preview (t.me/s/<channel>) မှ message များ ဆွဲယူသော class"""

    def __init__(self, channel_username: str, delay_sec: float = 1.0):
        self.channel = clean_channel_name(channel_username)
        self.base_url = f"https://t.me/s/{self.channel}"
        self.delay_sec = delay_sec
        self.session = requests.Session()
        self.session.headers.update(HEADERS)

    @staticmethod
    def _extract_text(msg_div) -> str:
        for text_el in msg_div.select(".tgme_widget_message_text"):
            if not text_el.find_parent(class_="tgme_widget_message_reply"):
                for br in text_el.find_all("br"):
                    br.replace_with("\n")
                return text_el.get_text().strip()
        return ""

    @staticmethod
    def _get_next_before_id(soup) -> Optional[str]:
        more_link = soup.find("a", class_="tme_messages_more", attrs={"data-before": True})
        if more_link:
            return more_link["data-before"]
        prev_link = soup.find("link", rel="prev")
        if prev_link and prev_link.get("href"):
            query = parse_qs(urlparse(prev_link["href"]).query)
            if "before" in query:
                return query["before"][0]
        return None

    def scrape(
        self,
        start_dt: datetime,
        end_dt: datetime,
        start_before_id: Optional[int] = None,
        on_progress: Optional[Callable[[int, Optional[datetime], int], None]] = None,
    ) -> List[Dict]:
        collected: Dict[int, Dict] = {}
        before_id = str(start_before_id) if start_before_id else None
        page = 0

        while True:
            page += 1
            params = {"before": before_id} if before_id else None
            resp = self.session.get(self.base_url, params=params, timeout=20)
            resp.raise_for_status()

            soup = BeautifulSoup(resp.text, "html.parser")
            divs = soup.select("div.tgme_widget_message[data-post]")
            if not divs:
                break

            oldest_dt: Optional[datetime] = None
            for div in divs:
                try:
                    msg_id = int(div.get("data-post", "").split("/")[-1])
                except ValueError:
                    continue

                time_tag = div.select_one("a.tgme_widget_message_date time[datetime]")
                if not time_tag:
                    continue

                sent_dt_mm = datetime.fromisoformat(
                    time_tag["datetime"].replace("Z", "+00:00")
                ).astimezone(MM_TZ)

                if oldest_dt is None or sent_dt_mm < oldest_dt:
                    oldest_dt = sent_dt_mm

                if start_dt <= sent_dt_mm <= end_dt:
                    text = self._extract_text(div)
                    if not text:
                        continue
                    link = f"https://t.me/{self.channel}/{msg_id}"
                    collected[msg_id] = EARMessageParser.parse(text, sent_dt_mm, link)

            if on_progress:
                on_progress(page, oldest_dt, len(collected))

            if oldest_dt and oldest_dt < start_dt:
                break

            next_before = self._get_next_before_id(soup)
            if not next_before or str(next_before) == str(before_id):
                break

            before_id = next_before
            time.sleep(self.delay_sec)

        return [collected[k] for k in sorted(collected.keys())]


class ExcelExporter:
    """EAR sheet format အတိုင်း in-memory Excel (.xlsx) bytes ထုတ်ပေးသော class"""

    COLUMNS = [
        ("No.Sorty", None, 10),
        ("Date", None, 14),
        ("Aircraft", None, 18),
        ("Departure Base", "F4CCCC", 16),
        ("Departure Time", "F4CCCC", 15),
        ("Direction", "F4CCCC", 24),
        ("Passing (From Base)", "FFF2CC", 18),
        ("Flying Place", "FFF2CC", 28),
        ("Passing Time", "FFF2CC", 15),
        ("Direction", "FFF2CC", 24),
        ("Arrival Base", "9FC5E8", 16),
        ("Arrival Time", "9FC5E8", 15),
        ("Direction(From)", "9FC5E8", 26),
        ("Remark", None, 22),
        ("Message Sent Time (MMT)", "D9EAD3", 23),
        ("Raw Message", "EFEFEF", 55),
        ("Message Link", "EFEFEF", 28),
    ]

    @classmethod
    def to_bytes(cls, rows: List[Dict], sheet_title: str = "EAR") -> bytes:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = sheet_title[:31] or "EAR"

        header_font = Font(name="Arial", size=10, bold=True)
        body_font = Font(name="Arial", size=10)

        for col_idx, (title, hex_fill, width) in enumerate(cls.COLUMNS, start=1):
            cell = ws.cell(row=1, column=col_idx, value=title)
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if hex_fill:
                cell.fill = PatternFill(start_color=hex_fill, end_color=hex_fill, fill_type="solid")
            ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = width

        ws.freeze_panes = "A2"

        for idx, r in enumerate(rows, start=1):
            excel_row = idx + 1
            values = [
                idx,
                r["Date"],
                r["Aircraft"],
                r["Departure Base"],
                r["Departure Time"],
                r["Direction_Dep"],
                r["Passing (From Base)"],
                r["Flying Place"],
                r["Passing Time"],
                r["Direction_Pass"],
                r["Arrival Base"],
                r["Arrival Time"],
                r["Direction(From)"],
                r["Remark"],
                r["Message Sent Time (MMT)"],
                r["Raw Message"],
                r["Message Link"],
            ]
            for col_idx, val in enumerate(values, start=1):
                c = ws.cell(row=excel_row, column=col_idx, value=val)
                c.font = body_font
                if col_idx == 2 and val:
                    c.number_format = "d/mmm/yyyy"
                elif col_idx in (5, 9, 12) and val:
                    c.number_format = "h:mm"

        buffer = io.BytesIO()
        wb.save(buffer)
        buffer.seek(0)
        return buffer.getvalue()


