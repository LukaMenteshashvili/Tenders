#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os, re, time, sys
from datetime import datetime, timedelta
from urllib.parse import urljoin, urlparse
import requests
from bs4 import BeautifulSoup, NavigableString, Tag

try:
    import pandas as pd
except Exception as ex:
    print("[FATAL] pandas required (pip install pandas openpyxl):", ex); sys.exit(1)

# === Google Sheets (Application Default Credentials; no key files) ===
import google.auth
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

# ===================== Config =====================
BASE = "https://tenders.ge"
START_URL = os.getenv("START_URL", "https://tenders.ge/?f=tags&s=it-equipment")
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126 Safari/537.36"

# Page controls can be overridden via env vars or CLI
PAGE_PARAM = os.getenv("PAGE_PARAM", "page")
PAGE_FROM  = int(os.getenv("PAGE_FROM", "1"))
PAGE_TO    = int(os.getenv("PAGE_TO", "1"))

# Google Sheets target (REQUIRED: set SPREADSHEET_ID on Cloud Run)
SPREADSHEET_ID = os.getenv("SPREADSHEET_ID")
SHEET_NAME     = os.getenv("SHEET_NAME", "Tenders")

GE_MONTHS_SHORT = {"იან":1,"თებ":2,"მარ":3,"აპრ":4,"მაი":5,"ივნ":6,"ივლ":7,"აგვ":8,"სექ":9,"ოქტ":10,"ნოემ":11,"დეკ":12}
GE_MONTHS_FULL  = {"იანვარი":1,"თებერვალი":2,"მარტი":3,"აპრილი":4,"მაისი":5,"ივნისი":6,"ივლისი":7,"აგვისტო":8,"სექტემბერი":9,"ოქტომბერი":10,"ნოემბერი":11,"დეკემბერი":12}
DATE_TOKEN_RE = re.compile(r"(\d{1,2})-([ა-ჰ]+)")
TENDER_CODE_RE = re.compile(r"\bT\d{4,6}\b")
SPACES_RE = re.compile(r"\s+")
LABEL_MAP = {
    "შესყიდვის ტიპი":"procurement_type",
    "ვაჭრობის ტიპი":"trade_type",
}

def norm(x:str)->str:
    return SPACES_RE.sub(" ", (x or "").strip())

def sess():
    s=requests.Session()
    s.headers.update({"User-Agent":UA,"Accept-Language":"ka,ru;q=0.7,en;q=0.6"})
    return s

def parse_badge_deadline(txt:str):
    txt=norm(txt); today=datetime.today()
    if txt in ("დღეს","დღესვე","დღე"): return {"raw":txt,"iso":today.strftime("%Y-%m-%d")}
    if txt in ("ხვალ",): return {"raw":txt,"iso":(today+timedelta(days=1)).strftime("%Y-%m-%d")}
    m=DATE_TOKEN_RE.search(txt)
    if not m: return {"raw":txt,"iso":None}
    d=int(m.group(1)); mon=GE_MONTHS_SHORT.get(m.group(2)[:4])
    if not mon: return {"raw":txt,"iso":None}
    year=today.year
    if datetime(year,mon,d) < today - timedelta(days=62): year+=1
    return {"raw":txt,"iso":f"{year:04d}-{mon:02d}-{d:02d}"}

def extract_page_items(soup:BeautifulSoup):
    rows=[]
    for a in soup.find_all("a", href=True):
        href=a["href"]; netloc=urlparse(href).netloc
        if netloc and netloc!=urlparse(BASE).netloc: continue
        if re.search(r"/tender/\d+", href) or TENDER_CODE_RE.search(a.get_text(" ", strip=True)):
            container=a
            for _ in range(5):
                if container.parent: container=container.parent
            txt=norm(a.get_text(" ", strip=True))
            cm=TENDER_CODE_RE.search(txt); code=cm.group(0) if cm else None
            title=norm(txt.split(code,1)[-1].lstrip(" -—")) if code else txt
            nearby=[norm(x) for x in container.find_all(string=True) if norm(x)]
            cands=[t for t in nearby if DATE_TOKEN_RE.search(t) or t in ("დღეს","ხვალ")]
            raw=iso=None
            if cands:
                raw=sorted(cands, key=len)[0]; iso=parse_badge_deadline(raw)["iso"]
            rows.append({"code":code,"title":title.lstrip("-— ").strip(),
                         "detail_url":urljoin(BASE, href),
                         "deadline_raw":raw,"deadline_iso":iso})
    out,seen=[],set()
    for r in rows:
        if r["detail_url"] not in seen:
            seen.add(r["detail_url"]); out.append(r)
    return out

def normalize_label(lbl:str)->str:
    lbl=norm(lbl).rstrip(":")
    for ka,en in LABEL_MAP.items():
        if lbl.startswith(ka): return en
    return re.sub(r"[^a-z0-9_]+","_",lbl.lower())

# ---------- Description rendering (preserve formatting & inline links) ----------
def html_to_readable_text(root: Tag) -> str:
    """
    Convert HTML description to readable text with inline links:
    - Paragraphs/headings separated by blank lines
    - Lists rendered as '- item'
    - <a> becomes 'anchor text: absolute_url'
    """
    pieces=[]
    def walk(node, in_li=False):
        if isinstance(node, NavigableString):
            pieces.append(str(node)); return
        if not isinstance(node, Tag): return
        name=node.name.lower()

        if name=="br":
            pieces.append("\n"); return

        if name in ("p","div","section","article","blockquote"):
            for c in node.children: walk(c)
            pieces.append("\n\n"); return

        if name in ("h1","h2","h3","h4","h5","h6"):
            pieces.append("\n\n"+node.get_text(strip=True)+"\n"); return

        if name in ("ul","ol"):
            for li in node.find_all("li", recursive=False):
                pieces.append("- ")
                for c in li.children: walk(c, in_li=True)
                pieces.append("\n")
            pieces.append("\n"); return

        if name=="li":
            pieces.append(("- " if not in_li else "") + node.get_text(" ", strip=True) + "\n"); return

        if name=="a":
            text = norm(node.get_text()) or "ბმული"
            href = node.get("href","").strip()
            if href and not href.startswith("#"):
                absu = urljoin(BASE, href)
                pieces.append(f"{text}: {absu}")
            else:
                pieces.append(text)
            return

        for c in node.children: walk(c, in_li=in_li)

    walk(root)
    txt="".join(pieces)
    txt=re.sub(r"[ \t]+\n", "\n", txt)
    txt=re.sub(r"\n{3,}", "\n\n", txt)
    return txt.strip()

def parse_detail(s:requests.Session, url:str)->dict:
    r=s.get(url)
    if r.status_code!=200: return {"detail_error":f"HTTP {r.status_code}"}
    soup=BeautifulSoup(r.text,"lxml")
    data={}
    # Only these labeled fields
    blocks=[]
    for b in soup.select("li, .flex, .grid, .info, .details, .row, .list, .items"):
        t=norm(b.get_text(" ", strip=True))
        if ":" in t and len(t)<300: blocks.append(t)
    seen=set()
    for t in blocks:
        if t in seen: continue
        seen.add(t)
        label,val=t.split(":",1); key=normalize_label(label); val=norm(val)
        if key in ("procurement_type","trade_type"):
            data[key]=val
    # Description with inline links
    desc_container=None
    for sel in ("div.tab-content", ".description", ".content", "article", ".prose", ".tab"):
        node=soup.select_one(sel)
        if node and len(node.get_text(strip=True))>40:
            desc_container=node; break
    if not desc_container:
        cand=max(soup.find_all(["div","section","article"], recursive=True),
                 key=lambda t: len(t.get_text(strip=True)) if isinstance(t, Tag) else 0,
                 default=None)
        desc_container=cand
    data["description"]=html_to_readable_text(desc_container) if desc_container else None
    return data

# === Write DataFrame to Google Sheets (clears & replaces the tab) ===
def write_dataframe_to_gsheets(df: pd.DataFrame, spreadsheet_id: str, sheet_name: str):
    if not spreadsheet_id:
        raise RuntimeError("SPREADSHEET_ID env var is required")
    creds, _ = google.auth.default(scopes=[
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ])
    svc = build("sheets", "v4", credentials=creds, cache_discovery=False)

    # Ensure the sheet/tab exists; create if missing
    try:
        meta = svc.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
        titles = [s["properties"]["title"] for s in meta.get("sheets",[])]
        if sheet_name not in titles:
            svc.spreadsheets().batchUpdate(
                spreadsheetId=spreadsheet_id,
                body={"requests":[{"addSheet":{"properties":{"title":sheet_name}}}]}
            ).execute()
    except HttpError as e:
        raise RuntimeError(f"Sheets metadata error: {e}")

    # Clear and write
    header = list(df.columns)
    values = [header] + df.fillna("").astype(str).values.tolist()
    rng = f"{sheet_name}!A1"
    svc.values().clear(spreadsheetId=spreadsheet_id, range=f"{sheet_name}!A:ZZ").execute()
    svc.values().update(
        spreadsheetId=spreadsheet_id,
        range=rng,
        valueInputOption="RAW",
        body={"values": values}
    ).execute()

def main():
    # Optional CLI overrides for local/manual runs
    if len(sys.argv) > 1 and sys.argv[1].startswith("--"):
        import argparse
        ap = argparse.ArgumentParser(description="tenders.ge scraper (IT tag)")
        ap.add_argument("--from", dest="pg_from", type=int, default=PAGE_FROM)
        ap.add_argument("--to", dest="pg_to", type=int, default=PAGE_TO)
        ap.add_argument("--param", dest="pg_param", type=str, default=PAGE_PARAM)
        args = ap.parse_args()
        pg_from, pg_to, pg_param = args.pg_from, args.pg_to, args.pg_param
    else:
        pg_from, pg_to, pg_param = PAGE_FROM, PAGE_TO, PAGE_PARAM

    s=sess()
    all_rows=[]
    for pg in range(pg_from, pg_to+1):
        url = START_URL if pg==1 else f"{START_URL}&{pg_param}={pg}"
        print(f"[INFO] Fetch page {pg}: {url}")
        r=s.get(url)
        if r.status_code!=200:
            print(f"[WARN] HTTP {r.status_code} on page {pg}; stopping.")
            break
        soup=BeautifulSoup(r.text,"lxml")
        page_rows=extract_page_items(soup)
        print(f"[DEBUG] page {pg}: {len(page_rows)} items")
        known={x["detail_url"] for x in all_rows}
        all_rows.extend([x for x in page_rows if x["detail_url"] not in known])
        if not page_rows and pg>pg_from:
            break

    if not all_rows:
        print("[WARN] No tenders found.")
        cols=["code","title","deadline_raw","deadline_iso","detail_url",
              "procurement_type","trade_type","description"]
        df=pd.DataFrame(columns=cols)
        write_dataframe_to_gsheets(df, SPREADSHEET_ID, SHEET_NAME)
        return

    print("[INFO] Enriching with detail data…")
    for i,row in enumerate(all_rows,1):
        row.update(parse_detail(s, row["detail_url"]))
        if i%5==0: print(f"  - parsed {i}/{len(all_rows)}")
        time.sleep(0.4)

    cols=["code","title","deadline_raw","deadline_iso","detail_url",
          "procurement_type","trade_type","description"]
    df=pd.DataFrame(all_rows)
    for c in cols:
        if c not in df.columns: df[c]=None
    df=df[cols]

    write_dataframe_to_gsheets(df, SPREADSHEET_ID, SHEET_NAME)
    print(df.head(10).to_string(index=False, max_colwidth=100))
    print(f"\n[OK] Wrote {len(df)} rows to Google Sheet '{SHEET_NAME}'")

if __name__=="__main__":
    main()
