#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import os, io, json, base64, hashlib, datetime
import msoffcrypto, openpyxl

EXCEL_FILE     = os.environ.get("EXCEL_LOCAL_PATH", "/tmp/latest.xlsm")
EXCEL_PASSWORD = os.environ.get("EXCEL_PASSWORD", "00")
WEB_PASSWORD   = os.environ.get("WEB_PASSWORD", "")
ICLOUD_USER    = os.environ.get("ICLOUD_USER", "").strip()
ICLOUD_PASS    = os.environ.get("ICLOUD_PASS", "").strip()
FORCE_SYNC     = os.environ.get("FORCE_SYNC", "0") == "1"

START_DATE, END_DATE   = "2025-01-01", "2027-12-31"
APPLE_START, APPLE_END = "2026-01-01", "2027-12-31"
CAL_ACT = "活動"
STATE_FILE, DIST_DIR = "sync_state.json", "dist"

CAL_COLORS = {
    "我-N更":      "#00B0F0FF",
    "我-D更":      "#BF9000FF",
    "我-TR":       "#E5C100FF",
    "我-AL/CL/GH": "#ED7D31FF",
    "我-R假":      "#FF0000FF",
    "我-SL":       "#FFFF00FF",
    "我-TYP":      "#DB79DDFF",
    "我-其他更":    "#808080FF",
    "Amy-A更":     "#FFD14FFF",
    "Amy-P更":     "#BFDCACFF",
    "Amy-N更":     "#47CFFFFF",
    "Amy-o假":     "#FF6565FF",
    "Amy-AL":      "#F5B88FFF",
    "Amy-TR":      "#FFEAAFFF",
    "Amy-SL":      "#FFFF71FF",
    "Amy-其他":    "#B4A7D6FF",
    CAL_ACT:       "#E94917FF",
}

def cstr(v):
    if v is None: return ""
    s = str(v).strip()
    return "" if s in ("", "None") else s

def fnum(v):
    try: return float(v) if v not in (None, "") else 0.0
    except Exception: return 0.0

def to_date(v):
    if isinstance(v, datetime.datetime): return v.date()
    if isinstance(v, datetime.date): return v
    return None

def classify_my_shift(s):
    u = s.strip().upper()
    if "N/+" in u or u in ("N/OT", "TR/N", "N"): return "我-N更", "myn"
    if "D/+OT" in u: return "我-D更", "myd"
    if "TR" in u: return "我-TR", "mytr"
    if any(k in u for k in ("VMV", "ET", "AC", "D")) or u == "P-DAY": return "我-D更", "myd"
    if "TYP" in u or "TYL" in u: return "我-TYP", "mytyp"
    if u == "CL" or any(k in u for k in ("CL", "WB", "AL", "GH")): return "我-AL/CL/GH", "myoff"
    if "SL" in u: return "我-SL", "mysl"
    if u == "R": return "我-R假", "myr"
    return "我-其他更", "myoth"

def classify_amy_shift(s):
    u = s.strip().upper()
    if u == "SL": return "Amy-SL", "amysl"
    if u == "TR": return "Amy-TR", "amytr"
    if u == "AL" or u.startswith("AL/"): return "Amy-AL", "amyal"
    if u == "A" or u.startswith("A/"): return "Amy-A更", "amya"
    if u == "O" or u.startswith("O/") or "O" in u: return "Amy-o假", "amyo"
    if u == "N" or u.startswith("N/") or "N" in u: return "Amy-N更", "amyn"
    if u == "P" or u.startswith("P/") or "P" in u: return "Amy-P更", "amyp"
    return "Amy-其他", "amyoth"

def set_gh_output(k, v):
    p = os.environ.get("GITHUB_OUTPUT")
    if p:
        with open(p, "a", encoding="utf-8") as f:
            f.write(f"{k}={v}\n")

def load_excel(raw):
    of = msoffcrypto.OfficeFile(io.BytesIO(raw))
    if of.is_encrypted():
        dec = io.BytesIO()
        of.load_key(password=EXCEL_PASSWORD)
        of.decrypt(dec)
        data = dec.getvalue()
    else:
        data = raw

    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    ws_d = wb["每日表格"]
    d0, d1 = datetime.date.fromisoformat(START_DATE), datetime.date.fromisoformat(END_DATE)
    days, hmap = {}, None
    for row in ws_d.iter_rows(min_row=1, values_only=True):
        if hmap is None:
            hmap = {}
            for i, h in enumerate(row):
                k = cstr(h)
                if k and k not in hmap: hmap[k] = i
            continue
        d = to_date(row[0])
        if not d or not (d0 <= d <= d1): continue
        def g(name, fb):
            idx = hmap.get(name, fb)
            return row[idx] if idx < len(row) else None
        ds = d.isoformat()
        days[ds] = {
            "d": ds, "food": round(fnum(g("食飯", 1)), 2), "bread": round(fnum(g("麵包", 2)), 2),
            "drink": round(fnum(g("飲野", 3)), 2), "snack": round(fnum(g("零食", 4)), 2),
            "other": round(fnum(g("其他", 5)), 2), "total": round(fnum(g("總數", 6)), 2),
            "s": cstr(g("更表", 7)), "a": cstr(g("Amy更表", 8)), "e": cstr(g("活動", 9)),
            "k": cstr(g("其他:詳細說明", 10)), "l": cstr(g("記錄", 11)),
            "m": cstr(row[12] if len(row) > 12 else None),
            "n2": cstr(g("其他:詳細說明2", 13)),
        }

    hol_exact, hol_md, al_text = set(), set(), ""
    cal_name = next((n for n in wb.sheetnames if n.strip() == "日曆"), None)
    if cal_name:
        rows_c = list(wb[cal_name].iter_rows(min_row=1, max_row=46, max_col=14, values_only=True))
        if rows_c and len(rows_c[0]) >= 3: al_text = cstr(rows_c[0][2])
        for ri in range(2, min(45, len(rows_c))):
            if len(rows_c[ri]) > 12:
                hv = rows_c[ri][12]
                hd = to_date(hv)
                if hd:
                    (hol_md.add(f"{hd.month:02d}-{hd.day:02d}") if hd.year == 1900 else hol_exact.add(hd.isoformat()))
                elif isinstance(hv, str) and "/" in hv:
                    p = hv.strip().split("/")
                    if len(p) == 2 and p[0].isdigit() and p[1].isdigit():
                        hol_md.add(f"{int(p[1]):02d}-{int(p[0]):02d}")
        for wr in (3, 9, 15, 21, 27, 33, 39):
            if wr + 1 < len(rows_c):
                for ci in range(1, 8):
                    if ci < len(rows_c[wr]) and ci < len(rows_c[wr + 1]):
                        cd, mk = to_date(rows_c[wr][ci]), cstr(rows_c[wr + 1][ci])
                        if cd and mk and cd.isoformat() in days and not days[cd.isoformat()]["m"]:
                            days[cd.isoformat()]["m"] = mk

    al_deduct = {}
    if "公積金" in wb.sheetnames:
        for row in wb["公積金"].iter_rows(min_row=2, max_col=21, values_only=True):
            pdv = to_date(row[0])
            if pdv and len(row) > 19 and row[19] is not None:
                ym = f"{pdv.year:04d}-{pdv.month:02d}"
                al_deduct[ym] = round(al_deduct.get(ym, 0.0) + fnum(row[19]), 3)
    wb.close()
    hk_now = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8)))
    return {
        "updated_at": hk_now.strftime("%Y-%m-%d %H:%M"),
        "al_text": al_text, "al_deduct": al_deduct,
        "hol_exact": sorted(hol_exact), "hol_md": sorted(hol_md), "days": days,
    }

def ics_esc(s):
    return (s or "").replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\r\n", "\n").replace("\n", "\\n")

def make_ics(uid, date_str, title, notes):
    d0 = datetime.date.fromisoformat(date_str)
    d1 = d0 + datetime.timedelta(days=1)
    stamp = datetime.datetime.now(datetime.timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    return (
        "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//ExcelCalCloudSync//EN\r\nBEGIN:VEVENT\r\n"
        f"UID:{uid}\r\nDTSTAMP:{stamp}\r\nDTSTART;VALUE=DATE:{d0.strftime('%Y%m%d')}\r\n"
        f"DTEND;VALUE=DATE:{d1.strftime('%Y%m%d')}\r\nSUMMARY:{ics_esc(title)}\r\n"
        f"DESCRIPTION:{ics_esc(notes)}\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n"
    )

def build_apple_targets(payload):
    a0, a1 = datetime.date.fromisoformat(APPLE_START), datetime.date.fromisoformat(APPLE_END)
    t = {k: {} for k in CAL_COLORS}
    for ds, r in sorted(payload["days"].items()):
        d = datetime.date.fromisoformat(ds)
        if not (a0 <= d <= a1) or not (r["s"] or r["a"] or r["e"]): continue
        lines = []
        if r["s"]: lines.append(f"更表: {r['s']}")
        if r["a"]: lines.append(f"Amy更表: {r['a']}")
        if r["e"]: lines.append(f"活動: {r['e']}")
        lines.append(f"當日總消費: HKD {int(round(r['total'])):,}")
        if r["k"]: lines.append(f"明細: {r['k']}")
        if r["l"]: lines.append(f"記錄: {r['l']}")
        if r["n2"]: lines.append(f"備註2: {r['n2']}")
        common = "\n".join(lines)
        ymd = ds.replace("-", "")
        if r["s"]:
            cal_k, tag = classify_my_shift(r["s"])
            uid = f"excel-sync-{ymd}-{tag}@icloud"
            t[cal_k][uid] = {"uid": uid, "date": ds, "title": f"({r['s']})", "notes": f"{common}\n[EXCEL_SYNC:{ds}:{tag}]"}
        if r["a"]:
            cal_k, tag = classify_amy_shift(r["a"])
            uid = f"excel-sync-{ymd}-{tag}@icloud"
            t[cal_k][uid] = {"uid": uid, "date": ds, "title": f"[Amy] {r['a']}", "notes": f"{common}\n[EXCEL_SYNC:{ds}:{tag}]"}
        if r["e"]:
            uid = f"excel-sync-{ymd}-act@icloud"
            t[CAL_ACT][uid] = {"uid": uid, "date": ds, "title": r["e"], "notes": f"{common}\n[EXCEL_SYNC:{ds}:act]"}
    return t

def cal_display_name(c):
    try: return c.get_display_name() or c.name or ""
    except Exception: return c.name or ""

def set_cal_color(cal, hex_color):
    if not hex_color: return
    try:
        from caldav.elements import ical
        cal.set_properties([ical.CalendarColor(hex_color)])
    except Exception:
        pass

def sync_icloud_caldav(payload):
    if not ICLOUD_USER or not ICLOUD_PASS:
        print("⚠ 未設定 ICLOUD_USER / ICLOUD_PASS，跳過蘋果日曆同步。")
        return
    import caldav
    from icalendar import Calendar as ICal

    client = caldav.DAVClient(url="https://caldav.icloud.com/", username=ICLOUD_USER, password=ICLOUD_PASS)
    principal = client.principal()
    existing_cals = {}
    for c in principal.calendars():
        nm = cal_display_name(c)
        if nm: existing_cals[nm] = c

    targets = build_apple_targets(payload)
    a0 = datetime.datetime.fromisoformat(APPLE_START)
    a1 = datetime.datetime.fromisoformat(APPLE_END) + datetime.timedelta(days=2)

    print(f"📅 [A1 iCloud CalDAV] 同步 ({APPLE_START} ~ {APPLE_END})")
    for cal_name, hex_color in CAL_COLORS.items():
        want = targets.get(cal_name, {})
        if cal_name not in existing_cals:
            if not want: continue
            print(f"  ➕ 自動建立 iCloud 子日曆：{cal_name} ({hex_color[:7]})")
            cal = principal.make_calendar(name=cal_name)
            set_cal_color(cal, hex_color)
        else:
            cal = existing_cals[cal_name]

        ex = {}
        try: evs = cal.search(start=a0, end=a1, event=True, expand=False)
        except Exception: evs = cal.events()
        for ev in evs:
            try:
                for comp in ICal.from_ical(ev.data).walk("VEVENT"):
                    uid = str(comp.get("uid", ""))
                    if uid.startswith("excel-sync-"):
                        ex[uid] = {"ev": ev, "title": str(comp.get("summary", "")), "notes": str(comp.get("description", ""))}
            except Exception:
                continue

        adds = [want[u] for u in want if u not in ex]
        upds = [want[u] for u in want if u in ex and (ex[u]["title"] != want[u]["title"] or ex[u]["notes"] != want[u]["notes"])]
        dels = [u for u in ex if u not in want]
        print(f"  [{cal_name}] 新增:{len(adds)} 更新:{len(upds)} 刪除:{len(dels)} 跳過:{len(want)-len(adds)-len(upds)}")

        for it in adds:
            cal.save_event(make_ics(it["uid"], it["date"], it["title"], it["notes"]))
        for it in upds:
            ev = ex[it["uid"]]["ev"]
            ev.data = make_ics(it["uid"], it["date"], it["title"], it["notes"])
            ev.save()
        for u in dels:
            ex[u]["ev"].delete()

def encrypt_payload(txt, pw):
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
    from cryptography.hazmat.primitives import hashes
    salt, iv = os.urandom(16), os.urandom(12)
    key = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=120000).derive(pw.encode("utf-8"))
    ct = AESGCM(key).encrypt(iv, txt.encode("utf-8"), None)
    return {"salt": base64.b64encode(salt).decode(), "iv": base64.b64encode(iv).decode(),
            "ct": base64.b64encode(ct).decode(), "iter": 120000}

HTML_TPL = r"""<!DOCTYPE html><html lang="zh-HK"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1,user-scalable=no,viewport-fit=cover">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
<meta name="apple-mobile-web-app-title" content="Excel日曆"><title>Excel 日曆</title>
<style>
:root{--bd:#262626;--bg:#e2efda;--hd:#c6e0b4;--sp:#d99694}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
body{margin:0;background:#111;color:#111;font-family:-apple-system,BlinkMacSystemFont,"PingFang HK","Noto Sans TC",sans-serif;padding:env(safe-area-inset-top) 0 env(safe-area-inset-bottom)}
#lock{position:fixed;inset:0;z-index:99;background:linear-gradient(145deg,#1b2430,#0d1117);display:none;align-items:center;justify-content:center;padding:20px}
.lcard{background:#1e2631;color:#f0f4f8;width:100%;max-width:340px;border-radius:18px;padding:26px 22px;text-align:center;box-shadow:0 20px 50px rgba(0,0,0,.5)}
.lcard input[type=password]{width:100%;padding:12px;border-radius:10px;border:1px solid #39485c;background:#121820;color:#fff;font-size:16px;margin:12px 0}
.lcard button{width:100%;padding:12px;border:0;border-radius:10px;background:#00b0f0;color:#fff;font-size:16px;font-weight:700;cursor:pointer;margin-top:10px}
.top{position:sticky;top:0;z-index:50;background:#1c1f24;color:#fff;padding:8px 10px;border-bottom:1px solid #333}
.row{display:flex;align-items:center;justify-content:space-between;gap:6px;margin-bottom:6px}
.g{display:flex;align-items:center;gap:6px}
.btn{background:#2f3540;color:#fff;border:0;border-radius:8px;padding:6px 11px;font-size:14px;font-weight:600;cursor:pointer}
.btn-y{background:#ffc000;color:#111}
.mlbl{font-size:18px;font-weight:800;min-width:104px;text-align:center}
.stats{display:flex;flex-wrap:wrap;gap:6px 10px;font-size:12px;color:#d8e1eb;align-items:center}
.pill{background:#282e38;padding:3px 8px;border-radius:6px}.pill b{color:#ffd14f}
#q{width:100%;padding:6px 10px;border-radius:8px;border:1px solid #3d4552;background:#12151a;color:#fff;font-size:13px;margin-top:6px}
#sr{display:none;background:#1c1f24;color:#fff;max-height:55vh;overflow-y:auto;border-bottom:2px solid #00b0f0;padding:6px 10px}
.sri{display:flex;justify-content:space-between;gap:8px;padding:7px 4px;border-bottom:1px solid #2c323d;font-size:13px;cursor:pointer}
.wrap{width:100%;overflow-x:auto;background:#fff}
table.cal{width:100%;border-collapse:collapse;table-layout:fixed;min-width:360px;background:var(--bg)}
table.cal th{background:var(--hd);font-size:12px;font-weight:700;border:1px solid var(--bd);padding:4px 2px}
table.cal th.sun{color:#f00}table.cal th.wk{width:42px;background:#d9e1f2;font-size:11px}
table.cal td{border:1px solid var(--bd);padding:0;vertical-align:top}
.dc{display:flex;flex-direction:column;cursor:pointer;background:var(--bg)}
.rd{font-size:12px;font-style:italic;text-align:right;padding:1px 4px;height:19px;line-height:17px;border-bottom:1px solid var(--bd);white-space:nowrap}
.rs,.ra{font-size:11px;text-align:center;height:19px;line-height:18px;border-bottom:1px solid var(--bd);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;padding:0 2px}
.re{font-size:11px;text-align:center;height:28px;line-height:13px;border-bottom:1px solid var(--bd);display:flex;align-items:center;justify-content:center;padding:1px 2px;overflow:hidden}
.re span{display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden;word-break:break-all}
.rp{font-size:10px;text-align:center;height:17px;line-height:16px;background:var(--sp);white-space:nowrap;overflow:hidden}
.wkc{background:#edf2f8;text-align:center;vertical-align:middle!important;font-size:10px;padding:2px!important}
.wkn{font-weight:800;font-size:11px;color:#244061;margin-bottom:3px}.wks{font-size:9px;color:#7a2626;word-break:break-all}
#ov{display:none;position:fixed;inset:0;z-index:200;background:rgba(0,0,0,.6);align-items:flex-end;justify-content:center}
#ov.open{display:flex}
.md{background:#1d2229;color:#f2f5f8;width:100%;max-width:520px;border-radius:18px 18px 0 0;padding:18px 18px 26px;max-height:82vh;overflow-y:auto}
.mh{display:flex;justify-content:space-between;align-items:center;border-bottom:1px solid #313946;padding-bottom:10px;margin-bottom:12px}
.mh h3{margin:0;font-size:18px}.cb{background:#313946;color:#fff;border:0;border-radius:8px;padding:5px 12px;cursor:pointer}
.bdg{display:inline-block;padding:4px 10px;border-radius:6px;font-size:13px;font-weight:700;color:#111;margin:0 6px 10px 0}
.sb{background:#13171d;border-radius:10px;padding:10px 12px;margin-bottom:10px;font-size:13px;line-height:1.5;white-space:pre-wrap;word-break:break-word}
.st{font-size:11px;color:#8c9db2;margin-bottom:4px;font-weight:700}
.sg{display:grid;grid-template-columns:repeat(3,1fr);gap:6px;margin-top:4px}
.si{background:#202630;border-radius:6px;padding:6px;text-align:center}.si div{font-size:10px;color:#9fb0c3}.si b{font-size:13px;color:#ffd14f}
@media(min-width:768px){.rd{font-size:14px;height:24px;line-height:22px}.rs,.ra{font-size:13px;height:24px;line-height:23px}.re{font-size:13px;height:36px;line-height:16px}.rp{font-size:12px;height:22px;line-height:21px}table.cal th.wk{width:64px}.md{border-radius:18px;margin:auto}#ov{align-items:center;padding:20px}}
</style></head><body>
<div id="lock"><div class="lcard"><h2 style="margin:0 0 6px">🔒 Excel 日曆</h2><p style="margin:0;font-size:13px;color:#9fb0c3">AES-256-GCM 加密保護</p>
<input id="pw" type="password" placeholder="請輸入解鎖密碼"><label style="font-size:13px;color:#c7d4e2"><input id="rem" type="checkbox" checked> 記住此裝置（下次免重輸）</label>
<button id="ubtn">解鎖進入</button><div id="lerr" style="color:#ff6b6b;font-size:13px;margin-top:8px"></div></div></div>
<div id="app" style="display:none"><div class="top"><div class="row"><div class="g"><button class="btn" id="pb">◀</button><div class="mlbl" id="ml"></div><button class="btn" id="nb">▶</button></div>
<div class="g"><button class="btn btn-y" id="tb">今日</button><button class="btn" id="wb">週</button></div></div>
<div class="stats"><div class="pill">每月: <b id="sm"></b></div><div class="pill">每年: <b id="sy"></b></div><div class="pill" id="alw" style="display:none"><b id="sal"></b></div><span id="su" style="font-size:10px;color:#8c9db2"></span></div>
<input id="q" type="search" placeholder="🔍 搜尋活動 / 更表 / 明細"></div>
<div id="sr"></div><div class="wrap"><table class="cal"><thead><tr><th>星期一</th><th>星期二</th><th>星期三</th><th>星期四</th><th>星期五</th><th>星期六</th><th class="sun">星期日</th><th class="wk" id="wkth">週數</th></tr></thead><tbody id="cb"></tbody></table></div></div>
<div id="ov"><div class="md" id="mb"></div></div>
<script>
const ENC=__ENC__,$=id=>document.getElementById(id);
let D=null,Y=new Date().getFullYear(),M=new Date().getMonth()+1,SW=innerWidth>=500;
const b2u=b=>Uint8Array.from(atob(b),c=>c.charCodeAt(0));
const esc=s=>(s||"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const has=(s,k)=>(s||"").toLowerCase().includes(k.toLowerCase()),eq=(s,k)=>(s||"").trim().toLowerCase()===k.toLowerCase();
const hkd=n=>{const v=Math.round(n||0);return(v<0?"-HKD ":"HKD ")+Math.abs(v).toLocaleString("en-US")};
const iso=d=>`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`;
function stS(v){if(!v)return"";if(has(v,"N/+"))return"background:#00B0F0;";if(has(v,"D/+OT"))return"background:#FFE699;color:#FF0000;";if(eq(v,"N/OT"))return"background:#BDD7EE;color:#FF0000;";if(eq(v,"TR/N")||eq(v,"N"))return"background:#00B0F0;";if(has(v,"VMV")||eq(v,"P-DAY")||has(v,"ET")||has(v,"AC")||has(v,"TR"))return"background:#BF9000;";if(has(v,"TYP")||has(v,"TYL"))return"background:#DB79DD;";if(has(v,"D"))return"background:#BF9000;";if(eq(v,"CL")||has(v,"WB")||has(v,"AL")||has(v,"GH"))return"background:#ED7D31;";if(has(v,"SL"))return"background:#FFFF00;";if(eq(v,"R"))return"background:#FF0000;";return""}
function stA(v){if(!v)return"";if(eq(v,"SL"))return"background:#FFFF71;";if(eq(v,"o/exam"))return"background:linear-gradient(90deg,#FF6564,#7030A0);";if(eq(v,"A/exam"))return"background:linear-gradient(90deg,#FFD14F,#7030A0);";if(eq(v,"N/exam"))return"background:linear-gradient(90deg,#47CFFF,#7030A0);";if(eq(v,"P/exam"))return"background:linear-gradient(90deg,#BFDCAC,#7030A0);";if(eq(v,"Al/exam"))return"background:linear-gradient(90deg,#F5B88F,#7030A0);";if(eq(v,"TR"))return"background:#FFEAAF;";if(eq(v,"Al/TR"))return"background:linear-gradient(90deg,#F5B88F,#FFEAAF);";if(eq(v,"P/TR"))return"background:linear-gradient(90deg,#BFDCAC,#FFEAAF);";if(eq(v,"N/TR"))return"background:linear-gradient(90deg,#47CFFF,#FFEAAF);";if(eq(v,"o/TR"))return"background:linear-gradient(90deg,#FF6564,#FFEAAF);";if(eq(v,"A/TR"))return"background:linear-gradient(90deg,#FFD14F,#FFEAAF);";if(eq(v,"A"))return"background:#FFD14F;";if(has(v,"o"))return"background:#FF6565;";if(has(v,"N"))return"background:#47CFFF;";if(eq(v,"Al"))return"background:#F5B88F;";if(has(v,"P"))return"background:#BFDCAC;";return""}
function stE(v){if(!v)return"";if(has(v,"早會"))return"background:#C9C9C9;color:#00B050;";if(has(v,"生日"))return"background:#D8BFD8;color:#6A5ACD;";if(has(v,"3M"))return"background:#F381B2;";if(has(v,"吉吉")&&has(v,"咖啡"))return"background:linear-gradient(90deg,#F4B183,#BB843B);";if(has(v,"吉吉"))return"background:linear-gradient(90deg,#FFF,#F4B183);";if(has(v,"咖啡"))return"background:linear-gradient(90deg,#FFF,#BB843B);";if(has(v,"Amy"))return"background:#E94917;font-weight:700;";if(has(v,"返大陸"))return"background:#ED7D31;";if(has(v,"行山"))return"background:#C7A1E3;";if(has(v,"釣")||has(v,"獨木舟")||has(v,"滑雪")||has(v,"浮潛"))return"background:#5B9BD5;";if(has(v,"籃球")||has(v,"滑板")||has(v,"跑步")||has(v,"踩單車"))return"background:#DBDBDB;";if(has(v,"旅行")||has(v,"返"))return"background:#FFFF00;";if(has(v,"露營"))return"background:#FFC000;";if(has(v,"食飯")||has(v,"出街"))return"background:#B49EAE;";if(has(v,"影相"))return"background:#A5B7B4;";return""}
function stD(dt,inM,mk,isT,isH){let bg="",fg="",fw="400";if(mk){if(mk.includes("紅"))bg="#FF0000";else if(mk.includes("易"))bg="#FFC7CE";else if(mk.includes("排"))bg="#92D050";else if(mk.includes("預"))bg="#D8BFD8";else if(mk.includes("3"))bg="#8FAADC";else if(mk.includes("1"))bg="#F2F2F2"}if(!inM)fg="#808080";if(dt.getDay()===0||isH){fg="#FF0000";fw="700"}if(isT){bg="#FFC000";fg="#9C5700";fw="700"}return(bg?`background:${bg};`:"")+(fg?`color:${fg};`:"")+`font-weight:${fw};`}
function isoW(d){const t=new Date(Date.UTC(d.getFullYear(),d.getMonth(),d.getDate()));t.setUTCDate(t.getUTCDate()+4-(t.getUTCDay()||7));return String(Math.ceil((((t-new Date(Date.UTC(t.getUTCFullYear(),0,1)))/864e5)+1)/7)).padStart(2,"0")}
function render(){
  const he=new Set(D.hol_exact||[]),hm=new Set(D.hol_md||[]),tod=iso(new Date());
  $("ml").textContent=`${Y}年${M}月`;$("wkth").style.display=SW?"":"none";
  const mp=`${Y}-${String(M).padStart(2,"0")}-`,yp=`${Y}-`;let ms=0,ys=0;
  for(const[k,v]of Object.entries(D.days)){if(k.startsWith(mp))ms+=v.total||0;if(k.startsWith(yp))ys+=v.total||0}
  $("sm").textContent=hkd(ms);$("sy").textContent=hkd(ys);$("su").textContent="更新:"+D.updated_at;
  if(D.al_deduct&&Object.keys(D.al_deduct).length){const ym=`${Y}-${String(M).padStart(2,"0")}`;let dd=0;for(const[k,v]of Object.entries(D.al_deduct))if(k<=ym)dd+=v;$("sal").textContent="AL剩下:"+Math.round((90+((Y-2024)*12+M)*1.25-dd-1.25)*100)/100;$("alw").style.display=""}
  else if(D.al_text){$("sal").textContent=D.al_text;$("alw").style.display=""}
  const f=new Date(Y,M-1,1),st=new Date(Y,M-1,1-((f.getDay()+6)%7));let h="";
  for(let w=0;w<6;w++){let r="<tr>",ws=0;const m0=new Date(st.getFullYear(),st.getMonth(),st.getDate()+w*7);
    for(let i=0;i<7;i++){const dt=new Date(m0.getFullYear(),m0.getMonth(),m0.getDate()+i),ds=iso(dt),x=D.days[ds]||{s:"",a:"",e:"",total:0,m:""};ws+=x.total||0;
      const md=`${String(dt.getMonth()+1).padStart(2,"0")}-${String(dt.getDate()).padStart(2,"0")}`;
      r+=`<td><div class="dc" onclick="openD('${ds}')"><div class="rd" style="${stD(dt,dt.getMonth()+1===M,x.m,ds===tod,he.has(ds)||hm.has(md))}">${dt.getDate()}/${dt.getMonth()+1}</div><div class="rs" style="${stS(x.s)}">${esc(x.s)}</div><div class="ra" style="${stA(x.a)}">${esc(x.a)}</div><div class="re" style="${stE(x.e)}"><span>${esc(x.e)}</span></div><div class="rp">${hkd(x.total)}</div></div></td>`}
    if(SW)r+=`<td class="wkc"><div class="wkn">W${isoW(m0)}</div><div class="wks">${hkd(ws)}</div></td>`;h+=r+"</tr>"}
  $("cb").innerHTML=h}
window.openD=ds=>{const r=D.days[ds]||{s:"",a:"",e:"",food:0,bread:0,drink:0,snack:0,other:0,total:0,k:"",l:"",n2:""},dt=new Date(ds+"T00:00:00");
  $("mb").innerHTML=`<div class="mh"><h3>${ds}（星期${"日一二三四五六"[dt.getDay()]}）</h3><button class="cb" onclick="document.getElementById('ov').classList.remove('open')">關閉</button></div>`
  +(r.s?`<span class="bdg" style="${stS(r.s)||'background:#ccc;'}">我: ${esc(r.s)}</span>`:"")
  +(r.a?`<span class="bdg" style="${stA(r.a)||'background:#ccc;'}">Amy: ${esc(r.a)}</span>`:"")
  +(r.e?`<div class="sb"><div class="st">活動</div><div style="padding:4px 8px;border-radius:6px;color:#111;${stE(r.e)||'background:#e2efda;'}">${esc(r.e)}</div></div>`:"")
  +`<div class="sb"><div class="st">當日消費：${hkd(r.total)}</div><div class="sg"><div class="si"><div>食飯</div><b>${Math.round(r.food||0)}</b></div><div class="si"><div>麵包</div><b>${Math.round(r.bread||0)}</b></div><div class="si"><div>飲野</div><b>${Math.round(r.drink||0)}</b></div><div class="si"><div>零食</div><b>${Math.round(r.snack||0)}</b></div><div class="si"><div>其他</div><b>${Math.round(r.other||0)}</b></div><div class="si"><div>總數</div><b>${hkd(r.total)}</b></div></div></div>`
  +(r.k?`<div class="sb"><div class="st">其他:詳細說明</div>${esc(r.k)}</div>`:"")
  +(r.l?`<div class="sb"><div class="st">記錄</div>${esc(r.l)}</div>`:"")
  +(r.n2?`<div class="sb"><div class="st">其他:詳細說明2</div>${esc(r.n2)}</div>`:"");$("ov").classList.add("open")};
$("ov").onclick=e=>{if(e.target.id==="ov")$("ov").classList.remove("open")};
$("pb").onclick=()=>{if(--M<1){M=12;Y--}render()};$("nb").onclick=()=>{if(++M>12){M=1;Y++}render()};
$("tb").onclick=()=>{const n=new Date();Y=n.getFullYear();M=n.getMonth()+1;render()};$("wb").onclick=()=>{SW=!SW;render()};
$("q").oninput=e=>{const v=e.target.value.trim().toLowerCase(),sr=$("sr");if(!v){sr.style.display="none";return}
  const h=Object.values(D.days).filter(r=>`${r.d} ${r.s} ${r.a} ${r.e} ${r.k} ${r.l}`.toLowerCase().includes(v)).sort((a,b)=>b.d.localeCompare(a.d));
  sr.style.display="block";sr.innerHTML=h.length?`<div style="font-size:11px;color:#9fb0c3;padding:4px">找到 ${h.length} 筆</div>`+h.slice(0,80).map(r=>`<div class="sri" onclick="go('${r.d}')"><div><b>${r.d}</b> [${esc(r.s||"-")}/${esc(r.a||"-")}] ${esc(r.e||r.k.slice(0,28))}</div><div style="color:#ffd14f;white-space:nowrap">${hkd(r.total)}</div></div>`).join(""):`<div style="padding:8px;color:#9fb0c3">找不到「${esc(v)}」</div>`};
window.go=ds=>{const[y,m]=ds.split("-").map(Number);Y=y;M=m;$("q").value="";$("sr").style.display="none";render();openD(ds)};
async function dec(p){const km=await crypto.subtle.importKey("raw",new TextEncoder().encode(p),"PBKDF2",false,["deriveKey"]);
  const k=await crypto.subtle.deriveKey({name:"PBKDF2",salt:b2u(ENC.salt),iterations:ENC.iter,hash:"SHA-256"},km,{name:"AES-GCM",length:256},false,["decrypt"]);
  return JSON.parse(new TextDecoder().decode(await crypto.subtle.decrypt({name:"AES-GCM",iv:b2u(ENC.iv)},k,b2u(ENC.ct))))}
const start=o=>{D=o;$("lock").style.display="none";$("app").style.display="block";render()};
(async()=>{$("lock").style.display="flex";const sv=localStorage.getItem("excel_cal_pw");
  if(sv){try{start(await dec(sv));return}catch(_){localStorage.removeItem("excel_cal_pw")}}
  const goU=async()=>{$("lerr").textContent="";try{const o=await dec($("pw").value);if($("rem").checked)localStorage.setItem("excel_cal_pw",$("pw").value);start(o)}catch(_){$("lerr").textContent="密碼錯誤（請確認經 HTTPS 開啟）"}};
  $("ubtn").onclick=goU;$("pw").onkeydown=e=>{if(e.key==="Enter")goU()}})();
</script></body></html>"""

def build_web(payload):
    if not WEB_PASSWORD:
        raise SystemExit("❌ 未設定 WEB_PASSWORD Secret，為保私隱拒絕輸出未加密網頁。")
    os.makedirs(DIST_DIR, exist_ok=True)
    ps = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    enc = encrypt_payload(ps, WEB_PASSWORD)
    html = HTML_TPL.replace("__ENC__", json.dumps(enc, ensure_ascii=False))
    out_idx = os.path.join(DIST_DIR, "index.html")
    with open(out_idx, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"🌐 [B1 加密網頁] 已生成：{out_idx} ({len(html)//1024} KB)")

def main():
    if not os.path.exists(EXCEL_FILE):
        raise FileNotFoundError(f"找不到下載後的 Excel：{EXCEL_FILE}")
    with open(EXCEL_FILE, "rb") as f:
        raw = f.read()

    cur_hash = hashlib.sha256(raw).hexdigest()
    old_hash = ""
    if os.path.exists(STATE_FILE):
        try: old_hash = json.load(open(STATE_FILE, encoding="utf-8")).get("sha256", "")
        except Exception: old_hash = ""

    if not FORCE_SYNC and cur_hash == old_hash:
        print("⏭ OneDrive 最新.xlsm 無改動，跳過同步。")
        set_gh_output("changed", "false")
        return

    payload = load_excel(raw)
    print(f"📖 已解密載入：共 {len(payload['days'])} 天 | 紅日 {len(payload['hol_exact'])+len(payload['hol_md'])} 筆")
    build_web(payload)
    sync_icloud_caldav(payload)

    with open(STATE_FILE, "w", encoding="utf-8") as f:
        json.dump({"sha256": cur_hash, "updated_at": payload["updated_at"]}, f, ensure_ascii=False, indent=2)
    set_gh_output("changed", "true")
    print("✅ 雲端二合一同步完成！")

if __name__ == "__main__":
    main()
