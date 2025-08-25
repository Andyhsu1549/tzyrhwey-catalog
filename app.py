# app.py  (TZYR HWEY / 資輝企業 連接器&線材用)
import streamlit as st
import pandas as pd
from io import BytesIO
from PIL import Image
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import ImageReader
from reportlab.lib.units import mm
import os, math, datetime as dt

# =====================
# 基本設定 & 多語字典
# =====================
st.set_page_config(page_title="Connector Catalog Demo", layout="wide")

TEXT = {
    "lang_label": {"中文": "語言 / Language", "English": "Language / 語言"},
    "title": {"中文": "資輝企業｜連接器/線材 產品型錄 Demo", "English": "TZYR HWEY｜Connector & Cable Catalog Demo"},
    "caption": {
        "中文": "以 Excel 驅動：搜尋/多層篩選/批次更新（Upsert）/PDF 匯出/中英文切換。",
        "English": "Excel-driven: search, multi-level filters, batch upsert, PDF export, bilingual UI."
    },
    "sidebar_filters": {"中文": "篩選條件", "English": "Filters"},
    "search": {"中文": "關鍵字（型號/系列/規格/材質）", "English": "Search (Model / Series / Spec / Material)"},
    "category_main": {"中文": "大類", "English": "Category"},
    "series": {"中文": "系列", "English": "Series"},
    "iface": {"中文": "接口型式", "English": "Interface"},
    "pin": {"中文": "PIN 腳位", "English": "PIN"},
    "pitch": {"中文": "Pitch 間距", "English": "Pitch"},
    "orient": {"中文": "方向", "English": "Orientation"},
    "ip": {"中文": "防水等級", "English": "IP Rating"},
    "app_tags": {"中文": "應用標籤", "English": "Applications"},
    "material": {"中文": "材質", "English": "Material"},
    "more_options": {"中文": "更多選項", "English": "More Options"},
    "view_mode": {"中文": "顯示模式", "English": "View Mode"},
    "view_all": {"中文": "全部產品", "English": "All Products"},
    "view_new": {"中文": "僅顯示新增的", "English": "Only New"},
    "view_updated": {"中文": "僅顯示更新過的", "English": "Only Updated"},
    "list_header": {"中文": "產品列表（{n} 筆）", "English": "Product List ({n} items)"},
    "model": {"中文": "型號", "English": "Model"},
    "spec": {"中文": "規格", "English": "Spec"},
    "drawing": {"中文": "圖面連結", "English": "Drawing Link"},
    "img_failed": {"中文": "測試", "English": "TEST"},
    "export_pdf": {"中文": "輸出 PDF", "English": "Export PDF"},
    "export_desc": {"中文": "將目前篩選後的清單輸出為產品型錄 PDF。", "English": "Export the filtered list as a catalog PDF."},
    "generate_pdf": {"中文": "產生 PDF", "English": "Generate PDF"},
    "download_pdf": {"中文": "下載 產品型錄.pdf", "English": "Download Catalog.pdf"},
    "pdf_header_main": {"中文": "資輝企業 產品型錄", "English": "TZYR HWEY Product Catalog"},
    "pdf_header_sub": {"中文": "（內容由 Excel 匯入，可即時更新）", "English": "(Content imported from Excel, updates in real time)"},
    "pdf_no_image": {"中文": "無圖片", "English": "No Image"},
    "upsert_section": {"中文": "批次更新 / 新增 (Upsert)", "English": "Batch Update / Insert (Upsert)"},
    "upsert_expander": {"中文": "上傳更新檔 → 預覽差異 → 套用", "English": "Upload Update File → Preview Diff → Apply"},
    "upsert_uploader": {
        "中文": "上傳更新 Excel（需欄位：大類、系列、型號、接口型式、PIN、Pitch、方向、防水等級、規格、材質、應用標籤、圖面連結、圖片路徑）",
        "English": "Upload update Excel (columns required: Category, Series, Model, Interface, PIN, Pitch, Orientation, IP, Spec, Material, Applications, DrawingLink, ImagePath)"
    },
    "missing_cols": {"中文": "更新檔缺少欄位：", "English": "Missing columns in update file: "},
    "diff_counts": {"中文": "🆕 新增：{a} 筆，✏️ 變更：{b} 筆，✅ 相同：{c} 筆",
                    "English": "🆕 New: {a}  | ✏️ Updated: {b}  | ✅ Unchanged: {c}"},
    "apply_update": {"中文": "套用更新", "English": "Apply Update"},
    "backup_info": {"中文": "已自動備份：", "English": "Backup created: "},
    "update_done": {"中文": "更新完成！重新整理頁面即可查看最新清單。", "English": "Update completed! Refresh to see the latest list."},
    "excel_not_found": {"中文": "找不到 {f}，請先放置於專案根目錄。", "English": "Cannot find {f}. Please place it in the project root."}
}
def T(key, lang): return TEXT[key][lang]

# 語言選擇（sidebar 置頂）
lang = st.sidebar.selectbox(T("lang_label", "中文"), ["中文", "English"], index=0)

st.title(T("title", lang))
st.caption(T("caption", lang))

# =====================
# 基礎工具 & 欄位定義
# =====================
DEFAULT_EXCEL = "tzyrhwey_example.xlsx"  # 建議：資輝專用預設檔名
REQ = {
    "大類","系列","型號","接口型式","PIN","Pitch","方向","防水等級","規格","材質","應用標籤","圖面連結","圖片路徑"
}
DISPLAY_ORDER = ["大類","系列","型號","接口型式","PIN","Pitch","方向","防水等級","規格","材質","應用標籤","圖面連結","圖片路徑"]

def load_excel(path): return pd.read_excel(path).fillna("")
def save_excel(df, path): df.to_excel(path, index=False)
def backup_excel(path):
    ts = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    bak = path.replace(".xlsx", f"_{ts}.xlsx")
    os.replace(path, bak)
    return bak
def normalize_key(s): return str(s).strip().lower()

# =====================
# 載入主檔
# =====================
if os.path.exists(DEFAULT_EXCEL):
    df = load_excel(DEFAULT_EXCEL)
else:
    st.error(T("excel_not_found", lang).format(f=DEFAULT_EXCEL))
    df = pd.DataFrame(columns=list(REQ))

# 初始化 upsert 狀態
if "upsert_new" not in st.session_state: st.session_state.upsert_new = []
if "upsert_update" not in st.session_state: st.session_state.upsert_update = []

# =====================
# 側邊欄：搜尋 & 多層篩選 & 顯示模式
# =====================
with st.sidebar:
    st.header(T("sidebar_filters", lang))
    q = st.text_input(T("search", lang))
    # 動態提供多選（若欄位存在且非空）
    def multiselect_if(col, label_key):
        if col in df.columns and not df.empty:
            options = sorted([x for x in df[col].dropna().astype(str).unique().tolist() if x!=""])
            return st.multiselect(T(label_key, lang), options)
        return []
    cats   = multiselect_if("大類", "category_main")
    series = multiselect_if("系列", "series")
    iface  = multiselect_if("接口型式", "iface")
    pin    = multiselect_if("PIN", "pin")
    pitch  = multiselect_if("Pitch", "pitch")
    orient = multiselect_if("方向", "orient")
    iprate = multiselect_if("防水等級", "ip")
    apps   = multiselect_if("應用標籤", "app_tags")
    mats   = multiselect_if("材質", "material")

    st.markdown("---")
    st.markdown(f"### {T('more_options', lang)}")
    view_options = [T("view_all", lang), T("view_new", lang), T("view_updated", lang)]
    view_mode = st.selectbox(T("view_mode", lang), view_options, index=0)

# 基礎篩選
filtered = df.copy()
if not df.empty and q:
    ql = q.lower()
    filtered = filtered[filtered.apply(lambda r: ql in (" ".join(r.astype(str).values)).lower(), axis=1)]
def apply_multi(col, vals):
    global filtered
    if vals and col in filtered.columns:
        filtered = filtered[filtered[col].astype(str).isin(vals)]
for col, vals in [
    ("大類", cats), ("系列", series), ("接口型式", iface), ("PIN", pin),
    ("Pitch", pitch), ("方向", orient), ("防水等級", iprate), ("應用標籤", apps),
    ("材質", mats)
]: apply_multi(col, vals)

# 顯示模式（串接 Upsert 結果）
if view_mode == T("view_new", lang) and st.session_state.upsert_new:
    filtered = filtered[filtered["型號"].isin(st.session_state.upsert_new)]
elif view_mode == T("view_updated", lang) and st.session_state.upsert_update:
    filtered = filtered[filtered["型號"].isin(st.session_state.upsert_update)]

st.subheader(T("list_header", lang).format(n=len(filtered)))

# =====================
# 卡片式展示
# =====================
cols_per_row = 3
rows = math.ceil(len(filtered) / cols_per_row) if len(filtered) else 0
records = filtered.to_dict(orient="records") if len(filtered) else []

def label_pair(k, v):
    # 依語言產出「標籤：值」或「Label: value」
    if lang == "中文":
        return f"**{k}**：{v}"
    else:
        mapping = {
            "大類":"Category","系列":"Series","型號":"Model","接口型式":"Interface","PIN":"PIN",
            "Pitch":"Pitch","方向":"Orientation","防水等級":"IP Rating","規格":"Spec","材質":"Material",
            "應用標籤":"Applications","圖面連結":"Drawing","圖片路徑":"Image"
        }
        return f"**{mapping.get(k,k)}**: {v}"

for i in range(rows):
    row_cards = records[i*cols_per_row:(i+1)*cols_per_row]
    cols = st.columns(cols_per_row)
    for col, item in zip(cols, row_cards):
        with col:
            img_path = str(item.get("圖片路徑", ""))
            try:
                st.image(img_path, use_container_width=True)
            except Exception:
                st.image(Image.new("RGB",(600,400),(230,230,230)), use_container_width=True, caption=T("img_failed", lang))
            # 顯示主要重點欄位
            primary_fields = ["型號","系列","接口型式","PIN","Pitch","方向","防水等級","規格","材質","大類","應用標籤","圖面連結"]
            for f in primary_fields:
                if f in item and str(item[f]).strip() != "":
                    st.markdown(label_pair(f, item[f]), unsafe_allow_html=True)

st.divider()

# =====================
# PDF 匯出（多語）
# =====================
def make_catalog_pdf(items, lang_sel):
    buffer = BytesIO()
    c = canvas.Canvas(buffer, pagesize=A4)
    W, H = A4
    margin = 15 * mm

    def header():
        c.setFont("Helvetica-Bold", 14)
        c.drawString(margin, H - margin + 2*mm, TEXT["pdf_header_main"][lang_sel])
        c.setFont("Helvetica", 9)
        c.drawString(margin, H - margin - 3*mm, TEXT["pdf_header_sub"][lang_sel])
        c.line(margin, H - margin - 5*mm, W - margin, H - margin - 5*mm)

    header()
    y = H - margin - 12*mm
    img_max_w = 60 * mm
    img_max_h = 42 * mm
    line_gap = 6 * mm

    # 字典映射
    cap = {
        "中文": {"Model":"型號","Series":"系列","Interface":"接口型式","PIN":"PIN","Pitch":"Pitch",
                 "Orientation":"方向","IP":"防水等級","Spec":"規格","Material":"材質","Category":"大類",
                 "Apps":"應用標籤"},
        "English": {"Model":"Model","Series":"Series","Interface":"Interface","PIN":"PIN","Pitch":"Pitch",
                    "Orientation":"Orientation","IP":"IP Rating","Spec":"Spec","Material":"Material",
                    "Category":"Category","Apps":"Applications"}
    }[lang_sel]

    for it in items:
        if y < margin + img_max_h + 28*mm:
            c.showPage(); header(); y = H - margin - 12*mm

        # 圖片
        img_path = str(it.get("圖片路徑",""))
        img_reader = None
        if os.path.exists(img_path):
            try:
                img_reader = ImageReader(img_path)
                iw, ih = Image.open(img_path).size
                scale = min(img_max_w/iw, img_max_h/ih)
                dw, dh = iw*scale, ih*scale
                c.drawImage(img_reader, margin, y - dh, width=dw, height=dh, preserveAspectRatio=True, mask='auto')
            except Exception:
                img_reader = None
        if not img_reader:
            c.rect(margin, y - img_max_h, img_max_w, img_max_h)
            c.setFont("Helvetica", 8)
            c.drawCentredString(margin + img_max_w/2, y - img_max_h/2, TEXT["pdf_no_image"][lang_sel])

        tx = margin + img_max_w + 10*mm
        c.setFont("Helvetica-Bold", 12)
        c.drawString(tx, y, f"{cap['Model']}: {it.get('型號','')}")
        c.setFont("Helvetica", 10)
        liney = y - 14
        def draw_line(label, key):
            nonlocal liney
            val = str(it.get(key,""))
            if val:
                c.drawString(tx, liney, f"{label}: {val}")
                liney -= 12

        draw_line(cap["Series"], "系列")
        draw_line(cap["Interface"], "接口型式")
        draw_line(cap["PIN"], "PIN")
        draw_line(cap["Pitch"], "Pitch")
        draw_line(cap["Orientation"], "方向")
        draw_line(cap["IP"], "防水等級")
        draw_line(cap["Material"], "材質")
        draw_line(cap["Spec"], "規格")
        draw_line(cap["Category"], "大類")
        draw_line(cap["Apps"], "應用標籤")

        y = liney - line_gap

    c.save()
    buffer.seek(0)
    return buffer

st.subheader(TEXT["export_pdf"][lang])
st.write(TEXT["export_desc"][lang])
if st.button(TEXT["generate_pdf"][lang]):
    pdf_bytes = make_catalog_pdf(filtered.to_dict(orient="records"), lang)
    fname = "產品型錄.pdf" if lang == "中文" else "Catalog.pdf"
    st.download_button(TEXT["download_pdf"][lang], data=pdf_bytes, file_name=fname, mime="application/pdf")

st.divider()

# =====================
# 批次更新 / 新增 (Upsert)
# =====================
st.subheader(TEXT["upsert_section"][lang])
with st.expander(TEXT["upsert_expander"][lang], expanded=False):
    up_file = st.file_uploader(TEXT["upsert_uploader"][lang], type=["xlsx"])
    if up_file:
        df_up = pd.read_excel(up_file).fillna("")
        miss = REQ - set(df_up.columns)
        if miss:
            st.error(TEXT["missing_cols"][lang] + "、".join(miss))
        else:
            # 以「系列+型號」作為唯一鍵（連接器常見命名）
            if not df.empty:
                df["_key"] = (df["系列"].astype(str) + "|" + df["型號"].astype(str)).map(normalize_key)
            else:
                df["_key"] = []
            df_up["_key"] = (df_up["系列"].astype(str) + "|" + df_up["型號"].astype(str)).map(normalize_key)

            key_master = set(df["_key"].tolist()) if len(df) else set()
            key_up = set(df_up["_key"].tolist())

            to_insert = key_up - key_master
            to_check = key_up & key_master

            updates, same = [], []
            for k in to_check:
                row_m = df.loc[df["_key"]==k, list(REQ)].iloc[0]
                row_u = df_up.loc[df_up["_key"]==k, list(REQ)].iloc[0]
                if any(str(row_m[c]) != str(row_u[c]) for c in REQ):
                    updates.append(k)
                else:
                    same.append(k)

            st.write(TEXT["diff_counts"][lang].format(a=len(to_insert), b=len(updates), c=len(same)))
            st.session_state.upsert_new = df_up[df_up["_key"].isin(to_insert)]["型號"].tolist()
            st.session_state.upsert_update = df_up[df_up["_key"].isin(updates)]["型號"].tolist()

            if st.button(TEXT["apply_update"][lang], type="primary"):
                if os.path.exists(DEFAULT_EXCEL):
                    bak = backup_excel(DEFAULT_EXCEL)
                    st.info(TEXT["backup_info"][lang] + bak)

                # Base
                if len(df):
                    base = df.set_index("_key")
                else:
                    base = pd.DataFrame(columns=list(REQ)+["_key"]).set_index("_key")

                # Upsert
                for _, row in df_up.iterrows():
                    base.loc[row["_key"], list(REQ)] = row[list(REQ)]

                out = base.reset_index()[list(REQ)].fillna("")
                # 排序：大類 > 系列 > 型號
                for col in ["大類","系列","型號"]:
                    if col not in out.columns:
                        out[col] = ""
                out.sort_values(by=["大類","系列","型號"], inplace=True)
                save_excel(out, DEFAULT_EXCEL)
                st.success(TEXT["update_done"][lang])
