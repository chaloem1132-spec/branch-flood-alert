#!/usr/bin/env python3
"""ระบบประเมินความเสี่ยงและแจ้งเตือนน้ำท่วมรายสาขา
ข้อมูล: Open-Meteo Forecast (ฝน) + Open-Meteo Flood API (GloFAS ปริมาณน้ำในแม่น้ำ) — ฟรี ไม่ต้องใช้ key
รัน:  python flood_alert.py            (ข้อมูลจริง)
      python flood_alert.py --demo     (ข้อมูลจำลองเพื่อทดสอบระบบ)
"""
import argparse, csv, json, math, os, random, smtplib, statistics, sys, time, urllib.parse, urllib.request
import datetime as dt
from email.mime.text import MIMEText
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

HERE = Path(__file__).resolve().parent
TZ = dt.timezone(dt.timedelta(hours=7))
FORECAST_URL = "https://api.open-meteo.com/v1/forecast"
FLOOD_URL = "https://flood-api.open-meteo.com/v1/flood"
LEVELS = ["เขียว", "เหลือง", "ส้ม", "แดง"]
LEVEL_TH = ["ปกติ", "เฝ้าระวัง", "เตือนภัย", "อันตราย"]
THRESHOLDS = (25, 45, 65)  # คะแนนขั้นต่ำของเหลือง/ส้ม/แดง
PAST_DAYS_RAIN, PAST_DAYS_FLOW = 7, 60
THAIWATER_URL = "https://api-v3.thaiwater.net/api/v1/thaiwater30/public/waterlevel_load"
TW_MAX_AGE_H = 24        # ตัดข้อมูลสถานีที่ไม่อัปเดตเกินกี่ชั่วโมง
TW_RAIN_URL = "https://api-v3.thaiwater.net/api/v1/thaiwater30/public/rain_24h"
TW_RAIN_MAX_AGE_H = 12
TW_POINTS = {3: 5, 4: 15, 5: 25}   # situation_level -> คะแนน (1-2 = 0)
# กฎบังคับขึ้นระดับเตือนภัยจากสถานีล้นตลิ่ง (ระดับ 5): ต้องมีสถานีล้นห่างไม่เกิน TW_OVERRIDE_KM
# หรือมีสถานีล้นตลิ่งพร้อมกันตั้งแต่ TW_OVERRIDE_COUNT สถานีในรัศมีค้นหา  (นอกนั้นแค่เพิ่มคะแนน + แสดงเหตุผล)
TW_OVERRIDE_KM = 10
TW_OVERRIDE_COUNT = 3


# ---------- โหลดรายชื่อสาขา ----------
def load_branches(xlsx, geo_csv):
    geo = {r["ชื่อสาขา"]: r for r in csv.DictReader(open(geo_csv, encoding="utf-8-sig"))}
    ws = openpyxl.load_workbook(xlsx).active
    rows, out = list(ws.iter_rows(values_only=True)), []
    hdr = next(i for i, r in enumerate(rows) if r and r[0] == "ชื่อสาขา")
    for r in rows[hdr + 1:]:
        if not r[0]:
            continue
        g = geo.get(r[0])
        if not g:
            print(f"[warn] ไม่พบพิกัดของ '{r[0]}' ใน branches_geo.csv — ข้าม", file=sys.stderr)
            continue
        out.append(dict(name=r[0], province=r[1], address=r[2], region=r[3],
                        lat=float(g["lat"]), lon=float(g["lon"]),
                        susc=int(g["susceptibility"]), note=g.get("หมายเหตุ") or ""))
    return out


# ---------- ดึงข้อมูล ----------
def fetch(url, params, tries=6):
    q = url + "?" + urllib.parse.urlencode(params, safe=",")
    for i in range(tries):
        try:
            with urllib.request.urlopen(q, timeout=40) as f:
                d = json.load(f)
            return d if isinstance(d, list) else [d]
        except Exception as e:
            if i == tries - 1:
                raise
            wait = min(60, 5 * 2 ** i)
            print(f"[retry] {type(e).__name__}: {e} — ลองใหม่ใน {wait} วินาที ({i + 1}/{tries - 1})", file=sys.stderr)
            time.sleep(wait)


def coords(bs):
    return dict(latitude=",".join(str(b["lat"]) for b in bs), longitude=",".join(str(b["lon"]) for b in bs))


def split_by_today(dates, vals, today):
    past = [v for d, v in zip(dates, vals) if d < today]
    fut = [v for d, v in zip(dates, vals) if d >= today]
    return past, fut


def haversine(la1, lo1, la2, lo2):
    p = math.pi / 180
    a = math.sin((la2 - la1) * p / 2) ** 2 + math.cos(la1 * p) * math.cos(la2 * p) * math.sin((lo2 - lo1) * p / 2) ** 2
    return 12742 * math.asin(math.sqrt(a))


def _num(v):
    try: return float(v)
    except (TypeError, ValueError): return None


def fmt_diff(r):
    """ข้อความเทียบระดับน้ำกับตลิ่ง: ตัดหน่วย (ม.) ที่ไม่มีตัวเลขออก ถ้ามีตัวเลขจริงใน diff_wl_bank ให้ต่อท้ายเป็น 'x.xx ม.'"""
    text = (r.get("diff_wl_bank_text") or "").replace("( ม. )", "").replace("(ม.)", "").strip()
    if any(ch.isdigit() for ch in text):
        return text
    num = _num(r.get("diff_wl_bank"))
    if text and num is not None:
        return f"{text} {abs(num):.2f} ม."
    return text or None


def parse_thaiwater(d):
    """แปลง JSON ของ ThaiWater เป็นรายการสถานี (อ่านแบบยืดหยุ่น: ข้ามแถวที่รูปแบบไม่ตรง)"""
    rows = (d.get("waterlevel_data") or {}).get("data") if isinstance(d, dict) else None
    if rows is None and isinstance(d, dict): rows = d.get("data")
    out, now = [], dt.datetime.now(TZ)
    for r in rows or []:
        try:
            st = r["station"]; lat, lon = _num(st.get("tele_station_lat")), _num(st.get("tele_station_long"))
            if lat is None or lon is None: continue
            t = None
            try: t = dt.datetime.strptime(r.get("waterlevel_datetime", ""), "%Y-%m-%d %H:%M").replace(tzinfo=TZ)
            except ValueError: pass
            if t is None or (now - t).total_seconds() > TW_MAX_AGE_H * 3600: continue
            sit = r.get("situation_level")
            out.append(dict(name=(st.get("tele_station_name") or {}).get("th") or str(st.get("id")),
                            lat=lat, lon=lon, sit=int(sit) if sit is not None else None, time=r["waterlevel_datetime"],
                            diff=fmt_diff(r),
                            wl=_num(r.get("waterlevel_msl")), storage=_num(r.get("storage_percent"))))
        except (KeyError, TypeError, AttributeError, ValueError):
            continue
    return out


def load_thaiwater(out_dir, url=None, cname="waterlevel", parser=None):
    """ดึงสถานีวัดน้ำ ThaiWater 1 ครั้ง/รอบ (ไม่ต้องใช้ key) ถ้าล้มเหลวใช้แคชไม่เกิน 6 ชม."""
    url, parser = url or THAIWATER_URL, parser or parse_thaiwater
    cache = out_dir / f"thaiwater_{cname}_cache.json"
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "branch-flood-alert/1.0", "Accept": "application/json"})
        with urllib.request.urlopen(req, timeout=60) as f:
            raw = json.load(f)
        cache.write_text(json.dumps(raw, ensure_ascii=False), encoding="utf-8")
        return parser(raw), None
    except Exception as e:
        if cache.exists() and time.time() - cache.stat().st_mtime < 6 * 3600:
            return parser(json.loads(cache.read_text(encoding="utf-8"))), f"ใช้แคช (ดึงสดไม่ได้: {e})"
        return [], f"ดึง ThaiWater ไม่ได้: {e}"


def attach_thaiwater(bs, metrics, stations, radius):
    for b, m in zip(bs, metrics):
        near = sorted(((haversine(b["lat"], b["lon"], s["lat"], s["lon"]), s) for s in stations), key=lambda x: x[0])
        near = [(d, s) for d, s in near if d <= radius and s["sit"] is not None]
        m["tw_n"] = len(near)
        m["tw_n5"] = sum(1 for _, s in near if s["sit"] >= 5)
        if near:
            d, s = max(near, key=lambda x: (x[1]["sit"], -x[0]))   # สถานีที่วิกฤตสุดในรัศมี
            m["tw"] = dict(name=s["name"], km=round(d, 1), sit=s["sit"], diff=s["diff"], time=s["time"])
        else:
            m["tw"] = None


def parse_thaiwater_rain(d):
    rows = d.get("data") if isinstance(d, dict) else d
    if rows is None and isinstance(d, dict):
        rows = next((v for v in d.values() if isinstance(v, list)), None) or \
               next((v.get("data") for v in d.values() if isinstance(v, dict) and isinstance(v.get("data"), list)), None)
    out, now = [], dt.datetime.now(TZ)
    for r in rows or []:
        try:
            st = r["station"]; lat, lon, mm = _num(st.get("tele_station_lat")), _num(st.get("tele_station_long")), _num(r.get("rain_24h"))
            if None in (lat, lon, mm): continue
            t = dt.datetime.strptime(r["rainfall_datetime"], "%Y-%m-%d %H:%M").replace(tzinfo=TZ)
            if (now - t).total_seconds() > TW_RAIN_MAX_AGE_H * 3600: continue
            out.append(dict(name=(st.get("tele_station_name") or {}).get("th") or str(st.get("id")), lat=lat, lon=lon, mm=mm, time=r["rainfall_datetime"]))
        except (KeyError, TypeError, AttributeError, ValueError):
            continue
    return out


def attach_tw_rain(bs, metrics, stations, radius):
    for b, m in zip(bs, metrics):
        near = [(haversine(b["lat"], b["lon"], s["lat"], s["lon"]), s) for s in stations]
        near = [(d, s) for d, s in near if d <= radius]
        m["obs_n"] = len(near)
        if near:
            d, s = max(near, key=lambda x: x[1]["mm"])
            m["obs"] = dict(name=s["name"], km=round(d, 1), mm=s["mm"], time=s["time"])
        else:
            m["obs"] = None


def load_warnings(path):
    """ประกาศเตือนภัยที่เจ้าหน้าที่กรอกเองจาก กรมอุตุฯ/ปภ. (warnings.csv) — ข้ามรายการที่หมดอายุ"""
    out, now = [], dt.datetime.now(TZ).replace(tzinfo=None)
    if not Path(path).exists(): return out
    for r in csv.DictReader(open(path, encoding="utf-8-sig")):
        try:
            if not (r.get("จังหวัด") or "").strip() or r["จังหวัด"].lstrip().startswith("#"): continue
            exp = (r.get("หมดอายุ") or "").strip()
            if exp and dt.datetime.strptime(exp, "%Y-%m-%d %H:%M") < now: continue
            out.append(dict(area=r["จังหวัด"].strip(), level=max(1, min(3, int(r.get("ระดับ") or 2))), text=(r.get("ข้อความ") or "").strip()))
        except (ValueError, KeyError):
            print(f"[warn] warnings.csv อ่านแถวนี้ไม่ได้ข้าม: {r}", file=sys.stderr)
    return out


def apply_warnings(bs, metrics, warns):
    for b, m in zip(bs, metrics):
        m["warn"] = [w for w in warns if w["area"] in ("*", b["province"], b["region"])]


def collect_live(bs):
    today = dt.datetime.now(TZ).date().isoformat()
    rain = fetch(FORECAST_URL, dict(**coords(bs), daily="precipitation_sum,precipitation_probability_max",
                                    hourly="precipitation,soil_moisture_0_to_7cm", past_days=PAST_DAYS_RAIN, forecast_days=4, timezone="Asia/Bangkok"))
    try:
        flow = fetch(FLOOD_URL, dict(**coords(bs), daily="river_discharge",
                                     past_days=PAST_DAYS_FLOW, forecast_days=7))
    except Exception as e:
        print(f"[warn] ดึง Flood API ไม่ได้: {e} — ประเมินจากฝนอย่างเดียว", file=sys.stderr)
        flow = [None] * len(bs)
    res = []
    for b, r, f in zip(bs, rain, flow):
        d = r["daily"]
        past, fut = split_by_today(d["time"], [v or 0 for v in d["precipitation_sum"]], today)
        probs = [v or 0 for v in split_by_today(d["time"], d["precipitation_probability_max"], today)[1][:3]]
        h, nowh = r.get("hourly") or {}, dt.datetime.now(TZ).strftime("%Y-%m-%dT%H:00")
        ht = h.get("time", []); i0 = next((i for i, t in enumerate(ht) if t >= nowh), len(ht))
        pk = [v for v in (h.get("precipitation") or [])[i0:i0 + 72] if v is not None]
        sm = (h.get("soil_moisture_0_to_7cm") or [None] * (i0 + 1))[i0:i0 + 1]
        m = dict(rain_hour_peak=max(pk or [0]), soil=sm[0] if sm else None, elevation=r.get("elevation"), rain_past3=sum(past[-3:]), rain_past7=sum(past), rain_next3=sum(fut[:3]),
                 rain_peak=max(fut[:3] or [0]), rain_daily=fut[:4], rain_prob=max(probs or [0]),
                 flow_now=None, flow_peak=None, flow_ratio=None)
        if f and f.get("daily"):
            fd = f["daily"]
            hp, fu = split_by_today(fd["time"], fd["river_discharge"], today)
            hp, fu = [v for v in hp if v is not None], [v for v in fu if v is not None]
            if hp and fu and statistics.median(hp) > 0:
                m.update(flow_now=fu[0], flow_peak=max(fu), flow_ratio=max(fu) / statistics.median(hp))
        res.append(m)
    return res


def collect_demo(bs):
    rnd = random.Random(7)
    hot = {"สาขาพระนครศรีอยุธยา": 3, "สาขานครสวรรค์": 2.6, "สาขาสุราษฎร์ธานี": 2, "สาขาสงขลา (หาดใหญ่)": 1.4}
    res = []
    for b in bs:
        k = hot.get(b["name"], rnd.uniform(0, 0.6))
        daily = [round(rnd.uniform(0, 25) * k, 1) for _ in range(4)]
        res.append(dict(rain_past3=round(rnd.uniform(0, 60) * k, 1), rain_past7=round(rnd.uniform(0, 140) * k, 1),
                        rain_next3=round(sum(daily[:3]), 1), rain_peak=max(daily[:3]), rain_daily=daily,
                        rain_prob=min(100, int(30 + 25 * k + rnd.uniform(0, 15))),
                        rain_hour_peak=round(min(70, daily[0] * 1.5), 1), soil=round(min(0.5, 0.25 + 0.08 * k), 3), elevation=5,
                        obs_n=2, obs=None if k < 1 else dict(name="สถานีฝนจำลอง", km=8.0, mm=round(40 * k, 0), time="DEMO"),
                        warn=[dict(area=b["province"], level=2, text="ตัวอย่างประกาศจำลอง")] if k > 2.5 else [],
                        flow_now=100.0, flow_peak=100 * (1 + k * 0.9), flow_ratio=round(1 + k * 0.9, 2),
                        tw_n=3, tw=None if k < 1 else dict(name="สถานีจำลอง", km=round(rnd.uniform(3, 20), 1),
                        sit=5 if k > 2.5 else 4, diff="สูงกว่า/ใกล้ตลิ่ง (ข้อมูลจำลอง)", time="DEMO")))
    return res


# ---------- ให้คะแนน ----------
def assess(b, m):
    parts = {"ฝนคาดการณ์ 72 ชม.": min(30, m["rain_next3"] / 150 * 30),
             "ฝนสูงสุดรายวัน": min(15, m["rain_peak"] / 90 * 15),
             "ฝนสะสมย้อนหลัง 7 วัน": min(15, m["rain_past7"] / 200 * 15)}
    avail = 60
    hp = m.get("rain_hour_peak")
    if hp is not None: parts["ความเข้มฝนรายชั่วโมง"] = min(10, hp / 40 * 10); avail += 10
    if m.get("soil") is not None: parts["ดินอิ่มน้ำ"] = max(0, min(10, (m["soil"] - 0.30) / 0.15 * 10)); avail += 10
    if m.get("obs_n"):
        parts["ฝนตรวจวัดจริง 24 ชม."] = min(10, m["obs"]["mm"] / 100 * 10) if m["obs"] else 0; avail += 10
    r = m["flow_ratio"]
    if r is not None:
        parts["ปริมาณน้ำในแม่น้ำ"] = max(0, min(25, (r - 1) / 2 * 25))
        avail = 85
    tw = m.get("tw")
    if m.get("tw_n"):
        parts["สถานีวัดน้ำ ThaiWater"] = TW_POINTS.get(tw["sit"], 0) if tw else 0
        avail += 25
    base = sum(parts.values()) / avail * 100
    score = min(100, base * (0.8 + 0.1 * b["susc"]))
    lvl = sum(score >= t for t in THRESHOLDS)
    why = []
    if m["rain_peak"] >= 90: lvl = max(lvl, 2); why.append(f"ฝนหนักมากวันละ ≥90 มม. (คาด {m['rain_peak']:.0f} มม.)")
    elif m["rain_peak"] >= 35: why.append(f"ฝนหนักวันละ ≥35 มม. (คาด {m['rain_peak']:.0f} มม.)")
    if r is not None and r >= 3: lvl = max(lvl, 2); why.append(f"ปริมาณน้ำในแม่น้ำสูงเป็น {r:.1f} เท่าของปกติ")
    elif r is not None and r >= 1.8: why.append(f"ปริมาณน้ำในแม่น้ำสูงกว่าปกติ {r:.1f} เท่า")
    if m["rain_past7"] >= 100: why.append(f"ฝนสะสม 7 วันที่ผ่านมา {m['rain_past7']:.0f} มม. ดินอิ่มน้ำ")
    if hp is not None and hp >= 30: why.append(f"ฝนแรงสูงสุด {hp:.0f} มม./ชม. (เสี่ยงน้ำท่วมขังฉับพลัน)")
    if m.get("soil") is not None and m["soil"] >= 0.42: why.append(f"ดินอิ่มน้ำมาก ({m['soil']*100:.0f}% โดยปริมาตร)")
    o = m.get("obs")
    if o and o["mm"] >= 90: lvl = max(lvl, 2)
    if o and o["mm"] >= 50: why.append(f"ฝนตรวจวัดจริง {o['mm']:.0f} มม./24 ชม. ที่ {o['name']} (ห่าง {o['km']} กม.)")
    for w in m.get("warn") or []:
        lvl = max(lvl, w["level"]); why.insert(0, f"ประกาศเตือน: {w['text'] or 'มีประกาศเตือนภัยในพื้นที่'}")
    if tw and tw["sit"] >= 4:
        forced = tw["sit"] >= 5 and (tw["km"] <= TW_OVERRIDE_KM or m.get("tw_n5", 0) >= TW_OVERRIDE_COUNT)
        if forced: lvl = max(lvl, 2)
        label = "ล้นตลิ่ง" if tw["sit"] >= 5 else "น้ำสูงใกล้ตลิ่ง"
        detail = tw["diff"] or ""
        status = detail if detail.startswith(label) else (f"{label} — {detail}" if detail else label)
        why.append(f"สถานีวัดน้ำ {tw['name']} (ห่าง {tw['km']} กม.) {status}"
                   + (" (ไม่ยกระดับ: สถานีอยู่ไกลและมีสถานีล้นน้อย)" if tw["sit"] >= 5 and not forced else ""))
    if b["susc"] >= 4: why.append("พื้นที่เสี่ยงน้ำท่วมสูงตามประวัติ")
    if r is None and not m.get("tw_n") and not m.get("obs_n"): why.append("ไม่มีข้อมูลแม่น้ำ/สถานีวัดน้ำ ประเมินจากฝนอย่างเดียว")
    return dict(b, **m, score=round(score, 1), level=lvl, level_name=LEVELS[lvl], level_th=LEVEL_TH[lvl],
                reasons=why, parts={k: round(v, 1) for k, v in parts.items()})


# ---------- รายงาน ----------
def write_excel(results, path, demo):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "ความเสี่ยงน้ำท่วม"
    hdr = ["ระดับ", "คะแนน", "สาขา", "จังหวัด", "ภูมิภาค", "ฝนคาด 72 ชม. (มม.)", "ฝนสูงสุด/วัน (มม.)",
           "ฝนย้อนหลัง 7 วัน (มม.)", "น้ำในแม่น้ำ (เท่าของปกติ)", "โอกาสฝน (%)", "สถานีวัดน้ำ ThaiWater ใกล้สุดที่วิกฤตสุด", "ระดับสถานี (1-5)", "ฝนตรวจวัดจริง 24 ชม. สูงสุดในรัศมี (มม.)", "ฝนแรงสุด (มม./ชม.)", "ความชื้นดิน (%)", "ความสูงพื้นที่ (ม.)", "เหตุผล", "ที่อยู่"]
    ws.append([("⚠ ข้อมูลจำลอง (DEMO) ห้ามใช้ตัดสินใจจริง" if demo else
                f"ประเมินเมื่อ {dt.datetime.now(TZ):%Y-%m-%d %H:%M} (เวลาไทย)")]); ws.append(hdr)
    fills = ["C6EFCE", "FFEB9C", "F8CBAD", "FF9B9B"]
    for c in ws[2]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9D9D9")
    for x in results:
        ws.append([f"{x['level_name']} ({x['level_th']})", x["score"], x["name"], x["province"], x["region"],
                   round(x["rain_next3"], 1), round(x["rain_peak"], 1), round(x["rain_past7"], 1),
                   None if x["flow_ratio"] is None else round(x["flow_ratio"], 2), x["rain_prob"],
                   None if not x.get("tw") else f"{x['tw']['name']} ({x['tw']['km']} กม.)",
                   None if not x.get("tw") else x["tw"]["sit"],
                   None if not x.get("obs") else x["obs"]["mm"], x.get("rain_hour_peak"),
                   None if x.get("soil") is None else round(x["soil"] * 100, 1), x.get("elevation"), "; ".join(x["reasons"]), x["address"]])
        ws.cell(ws.max_row, 1).fill = PatternFill("solid", fgColor=fills[x["level"]])
    for col, w in zip("ABCDEFGHIJKLMNOPQR", [18, 8, 30, 16, 22, 14, 14, 16, 18, 10, 34, 12, 18, 14, 12, 12, 60, 60]): ws.column_dimensions[col].width = w
    ws.freeze_panes = "A3"; wb.save(path)


def _asset(name):
    """หาไฟล์ใน vendor/ ก่อน ถ้าไม่มีให้หาที่โฟลเดอร์หลัก (รองรับการอัปโหลดแบบไม่มีโฟลเดอร์ย่อย)"""
    p = HERE / "vendor" / name
    return p if p.exists() else HERE / name


def write_dashboard(payload, path):
    html = (HERE / "dashboard_template.html").read_text(encoding="utf-8")
    data = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    css, js = _asset("leaflet.css").read_text(encoding="utf-8"), _asset("leaflet.js").read_text(encoding="utf-8")
    html = html.replace("/*__LEAFLET_CSS__*/", css).replace("/*__LEAFLET_JS__*/", js)   # ฝัง Leaflet ให้ไฟล์เดียวเปิดได้เลย
    bg = _asset("bg.json").read_text(encoding="utf-8")
    path.write_text(html.replace("__BG__", bg).replace("__DATA__", data), encoding="utf-8")


def near_any(bs, lat, lon, radius):
    return any(haversine(b["lat"], b["lon"], lat, lon) <= radius for b in bs)


# ---------- แจ้งเตือน ----------
def post_json(url, body, headers):
    req = urllib.request.Request(url, json.dumps(body).encode(), {"Content-Type": "application/json", **headers})
    urllib.request.urlopen(req, timeout=30).read()


def notify(text, subject):
    e, sent = os.environ.get, False
    if e("SMTP_HOST") and e("MAIL_TO"):
        msg = MIMEText(text, "plain", "utf-8"); msg["Subject"] = subject
        msg["From"] = e("MAIL_FROM", e("SMTP_USER", "")); msg["To"] = e("MAIL_TO")
        with smtplib.SMTP(e("SMTP_HOST"), int(e("SMTP_PORT", "587"))) as s:
            s.starttls()
            if e("SMTP_USER"): s.login(e("SMTP_USER"), e("SMTP_PASS", ""))
            s.send_message(msg, to_addrs=e("MAIL_TO").split(","))
        sent = True
    if e("LINE_CHANNEL_TOKEN"):  # LINE Messaging API (LINE Notify ปิดบริการแล้ว)
        h = {"Authorization": "Bearer " + e("LINE_CHANNEL_TOKEN")}
        m = [{"type": "text", "text": text[:4900]}]
        if e("LINE_TO"): post_json("https://api.line.me/v2/bot/message/push", {"to": e("LINE_TO"), "messages": m}, h)
        else: post_json("https://api.line.me/v2/bot/message/broadcast", {"messages": m}, h)
        sent = True
    if e("TELEGRAM_BOT_TOKEN") and e("TELEGRAM_CHAT_ID"):
        post_json(f"https://api.telegram.org/bot{e('TELEGRAM_BOT_TOKEN')}/sendMessage",
                  {"chat_id": e("TELEGRAM_CHAT_ID"), "text": text[:4000]}, {})
        sent = True
    return sent


def build_message(results, changed, demo):
    icon = ["🟢", "🟡", "🟠", "🔴"]
    lines = [("[DEMO] " if demo else "") + f"แจ้งเตือนความเสี่ยงน้ำท่วมสาขา ({dt.datetime.now(TZ):%d/%m/%Y %H:%M})"]
    for x in results:
        if x["level"] >= 2 or x["name"] in changed:
            lines.append(f"\n{icon[x['level']]} {x['name']} — {x['level_th']} ({x['score']:.0f}/100)"
                         f"\n  ฝนคาด 72 ชม. {x['rain_next3']:.0f} มม. | " + "; ".join(x["reasons"][:2]))
    cnt = [sum(x["level"] == i for x in results) for i in range(4)]
    lines.append(f"\nสรุป: แดง {cnt[3]} | ส้ม {cnt[2]} | เหลือง {cnt[1]} | เขียว {cnt[0]}")
    return "\n".join(lines)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--demo", action="store_true", help="ใช้ข้อมูลจำลองทดสอบระบบ")
    ap.add_argument("--xlsx", default=str(HERE / "branches.xlsx"))
    ap.add_argument("--out", default=str(HERE / "out"))
    ap.add_argument("--notify-min", type=int, default=2, help="ระดับต่ำสุดที่ส่งแจ้งเตือน 0-3 (ค่าเริ่มต้น 2=ส้ม)")
    ap.add_argument("--no-notify", action="store_true")
    ap.add_argument("--no-thaiwater", action="store_true", help="ไม่ใช้ข้อมูลสถานีวัดน้ำ ThaiWater")
    ap.add_argument("--tw-radius", type=float, default=25, help="รัศมีค้นหาสถานีวัดน้ำรอบสาขา (กม.) ค่าเริ่มต้น 25")
    ap.add_argument("--probe-thaiwater", action="store_true", help="ตรวจรูปแบบข้อมูลจริงของ ThaiWater แล้วจบ")
    a = ap.parse_args()
    out = Path(a.out); out.mkdir(parents=True, exist_ok=True)
    if a.probe_thaiwater:
        raw = json.load(urllib.request.urlopen(urllib.request.Request(THAIWATER_URL, headers={"User-Agent": "branch-flood-alert/1.0"}), timeout=60))
        rows = (raw.get("waterlevel_data") or {}).get("data") or raw.get("data") or []
        print("top-level keys:", list(raw)[:10], "| rows:", len(rows), "| parsed (สดใหม่+มีพิกัด):", len(parse_thaiwater(raw)))
        if rows: print(json.dumps(rows[0], ensure_ascii=False, indent=1)[:2500])
        rr = json.load(urllib.request.urlopen(urllib.request.Request(TW_RAIN_URL, headers={"User-Agent": "branch-flood-alert/1.0"}), timeout=60))
        print("\n[rain_24h] top-level keys:", list(rr)[:10], "| parsed:", len(parse_thaiwater_rain(rr)))
        rrows = rr.get("data") if isinstance(rr, dict) else rr
        if rrows: print(json.dumps(rrows[0], ensure_ascii=False, indent=1)[:1500])
        return

    bs = load_branches(a.xlsx, HERE / "branches_geo.csv")
    try:
        metrics = collect_demo(bs) if a.demo else collect_live(bs)
    except Exception as e:
        print(f"[error] ดึงข้อมูลพยากรณ์ฝน (Open-Meteo) ไม่ได้: {e}\n[error] คงแดชบอร์ดรอบก่อนไว้ จะลองใหม่ในรอบถัดไป", file=sys.stderr)
        return
    stations, rs = [], []
    if not a.demo and not a.no_thaiwater:
        stations, warn = load_thaiwater(out)
        if warn: print(f"[warn] {warn}", file=sys.stderr)
        if stations: attach_thaiwater(bs, metrics, stations, a.tw_radius)
        print(f"[info] ThaiWater: {len(stations)} สถานีที่ข้อมูลสดใหม่", file=sys.stderr)
        rs, rwarn = load_thaiwater(out, TW_RAIN_URL, "rain", parse_thaiwater_rain)
        if rwarn: print(f"[warn] ฝน ThaiWater: {rwarn}", file=sys.stderr)
        if rs: attach_tw_rain(bs, metrics, rs, a.tw_radius)
        print(f"[info] ThaiWater ฝน: {len(rs)} สถานีที่ข้อมูลสดใหม่", file=sys.stderr)
    if not a.demo:
        apply_warnings(bs, metrics, load_warnings(HERE / "warnings.csv"))
    for m in metrics: m.setdefault("tw", None); m.setdefault("tw_n", 0); m.setdefault("obs", None); m.setdefault("obs_n", 0); m.setdefault("warn", [])
    results = sorted((assess(b, m) for b, m in zip(bs, metrics)), key=lambda x: -x["score"])

    tag = "demo_" if a.demo else ""
    state_f = out / f"{tag}state.json"
    prev = json.loads(state_f.read_text()) if state_f.exists() else {}
    changed = {x["name"] for x in results if x["level"] >= a.notify_min and x["level"] > prev.get(x["name"], 0)}
    state_f.write_text(json.dumps({x["name"]: x["level"] for x in results}, ensure_ascii=False))

    if a.demo:
        rnd = random.Random(3); tws, rns = [], []
        for x in results:
            if x.get("tw"): tws.append(dict(n="สถานีจำลอง", lat=x["lat"] + .03, lon=x["lon"] + .03, sit=x["tw"]["sit"], diff=None))
            else: tws.append(dict(n="สถานีจำลอง", lat=x["lat"] - .04, lon=x["lon"] + .02, sit=rnd.choice([1, 2, 2]), diff=None))
            rns.append(dict(n="สถานีฝนจำลอง", lat=x["lat"] - .03, lon=x["lon"] - .03, mm=(x["obs"]["mm"] if x.get("obs") else round(rnd.uniform(0, 12), 1))))
    else:
        tws = [dict(n=t["name"], lat=t["lat"], lon=t["lon"], sit=t["sit"], diff=t["diff"]) for t in stations
               if t["sit"] is not None and near_any(bs, t["lat"], t["lon"], a.tw_radius)]
        rns = [dict(n=t["name"], lat=t["lat"], lon=t["lon"], mm=t["mm"]) for t in rs if near_any(bs, t["lat"], t["lon"], a.tw_radius)]
    payload = dict(generated=dt.datetime.now(TZ).isoformat(timespec="minutes"), demo=a.demo, results=results,
                   tw_stations=tws, rain_stations=rns, radius=a.tw_radius)
    (out / f"{tag}latest.json").write_text(json.dumps(payload, ensure_ascii=False, indent=1), encoding="utf-8")
    write_excel(results, out / f"{tag}flood_risk_{dt.datetime.now(TZ):%Y%m%d_%H%M}.xlsx", a.demo)
    write_dashboard(payload, out / f"{tag}dashboard.html")

    msg = build_message(results, changed, a.demo)
    print(msg)
    if changed and not a.no_notify:
        if not notify(msg, "แจ้งเตือนน้ำท่วมสาขา"):
            print("\n[info] ยังไม่ได้ตั้งค่าช่องทางแจ้งเตือน (ดู README) — แสดงผลบนหน้าจอเท่านั้น")


if __name__ == "__main__":
    main()
