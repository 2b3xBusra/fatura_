#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import sys, random, time, tempfile
import pandas as pd
import numpy as np
from datetime import datetime
from pathlib import Path
from io import BytesIO

# Flask kütüphanesi
from flask import Flask, render_template, request, send_file, redirect, url_for, send_from_directory

# PDF oluşturma için ReportLab kütüphanesi
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    Table, TableStyle, Paragraph, SimpleDocTemplate,
    Spacer, Image, PageBreak
)
from reportlab.pdfgen import canvas as pdfcanvas
from reportlab.lib.utils import ImageReader

# ======================== PATHS & GEOMETRY ========================
# Filigran (Watermark) Ayarları
WATERMARK_ENABLED = True
WATERMARK_OPACITY = 0.10
WATERMARK_ROTATION = 0
WATERMARK_WIDTH = 120 * mm

BASE = Path(__file__).resolve().parent
xls_path = BASE / "A.xlsx"
logo_path = BASE / "logo.png"
planes_dir = BASE / "UCAK"

# Sayfa boyutları ve kenar boşlukları
PAGE_W, PAGE_H = A4
LEFT_MARGIN   = 18*mm
RIGHT_MARGIN  = 18*mm
TOP_MARGIN    = 18*mm
BOTTOM_MARGIN = 18*mm
AVAILABLE_W   = PAGE_W - LEFT_MARGIN - RIGHT_MARGIN

# ======================== YARDIMCI FONKSİYONLAR ========================
styles=getSampleStyleSheet()
style_title      = ParagraphStyle("title", parent=styles["Heading1"], alignment=1, fontSize=15, leading=19)
style_cover_big  = ParagraphStyle("big",   parent=styles["Heading1"], alignment=1, fontSize=20, leading=26)
style_cover_sub  = ParagraphStyle("sub",   parent=styles["Normal"],  alignment=1, fontSize=10, textColor=colors.HexColor("#666"))
style_normal     = ParagraphStyle("normal",parent=styles["Normal"],  fontSize=9, leading=12)
style_val        = ParagraphStyle("val",   parent=styles["Normal"],  fontSize=9, leading=12, wordWrap="LTR")
style_expl       = ParagraphStyle("expl",  parent=styles["Normal"],  fontSize=9, leading=12, wordWrap="LTR")
style_h2         = ParagraphStyle("h2",    parent=styles["Heading2"], alignment=1, fontSize=12, leading=16)
style_expl_red  = ParagraphStyle("expl_red",  parent=style_expl,  textColor=colors.red)
style_val_red   = ParagraphStyle("val_red",   parent=style_val,   textColor=colors.red)
style_price_red = ParagraphStyle("price_red", parent=styles["Normal"], fontSize=9, leading=12, textColor=colors.red)

def P(x, style=style_val):
    return Paragraph("" if (x is None or (isinstance(x,float) and np.isnan(x))) else str(x), style)
def rand_reference(): return f"ZH{random.randint(0,99999):05d}"
def _is_cancelled(val) -> bool:
    if pd.isna(val): return False
    s = str(val).strip()
    try: return float(s) == 1.0
    except: return s.upper() in ("1",)
def build_invoice_lines(row, price_col="ALL"):
    ftype = str(row.get("TYPE","")).strip()
    eligible = set(type_map.get(ftype, set()))
    lines=[]; special={202,702,703,207}
    cancel_flag = _is_cancelled(row.get("CANCEL", 0))
    for code in sorted(c for c in eligible if c not in special):
        info=code_info.get(code); 
        if not info: continue
        qty = info["qty"].get(ftype,0)
        if qty>0:
            unit=float(info[price_col]); lines.append([code, info["desc"], unit, qty, unit*qty])
    ovf=row.get("OVF", np.nan)
    if not pd.isna(ovf) and str(ovf).strip()!="":
        try: q=int(float(ovf))
        except: q=0
        if q>0 and 202 in code_info:
            info=code_info[202]; unit=float(info[price_col])
            lines.append([202, info["desc"], unit, q, unit*q])
    if 207 in code_info:
        info=code_info[207]; unit=float(info[price_col])
        if ftype=="I": lines.append([207, info["desc"], unit, 1, unit*1])
        elif ftype=="I-I": lines.append([207, info["desc"], unit, 2, unit*2])
    if (not cancel_flag) and str(row.get("CAT","")).strip().upper()=="C" and 702 in code_info:
        info=code_info[702]; unit=float(info[price_col])
        lines.append([702, info["desc"], unit, 1, unit])
    if (not cancel_flag) and str(row.get("FUEL","")).strip().upper()=="F" and 703 in code_info:
        info=code_info[703]; unit=float(info[price_col])
        lines.append([703, info["desc"], unit, 1, unit])
    df=pd.DataFrame(lines, columns=["Code","Explanation","Unit Price (USD)","Qty","Amount (USD)"])
    return df.sort_values("Code").reset_index(drop=True) if not df.empty else df
def fmt_money(x):
    try: return f"{x:,.2f}"
    except: return str(x)
def service_header(story):
    if logo_path.exists():
        img=Image(str(logo_path)); img.drawHeight=22*mm; img.drawWidth=22*mm
        tbl=Table([[img, Paragraph("<b>SERVICE LIST</b>", style_title)]], colWidths=[24*mm, None], hAlign="LEFT")
        tbl.setStyle(TableStyle([("VALIGN",(0,0),(-1,-1),"MIDDLE"),("ALIGN",(1,0),(1,0),"CENTER"),("BOTTOMPADDING",(0,0),(-1,-1),6)]))
        story.append(tbl)
    else:
        story.append(Paragraph("SERVICE LIST", style_title))
    story.append(Spacer(1,4*mm))
def info_table(meta):
    data=[["Flight Date:", P(meta["date"])],["Call Sign:", P(meta["call"])],["Registration:",P(meta["reg"])],["Route:", P(meta["route"])],["Flight Type:", P(meta["type"])],["Currency:", P("USD")],["Reference:", P(meta["ref"])]]
    tbl=Table(data, colWidths=[28*mm, 72*mm], hAlign="LEFT")
    tbl.setStyle(TableStyle([("BOX",(0,0),(-1,-1),0.5,colors.black),("INNERGRID",(0,0),(-1,-1),0.25,colors.black),("ALIGN",(0,0),(0,-1),"RIGHT"),("FONTNAME",(0,0),(0,-1),"Helvetica-Bold"),("VALIGN",(0,0),(-1,-1),"MIDDLE"),("LEFTPADDING",(0,0),(-1,-1),6),("RIGHTPADDING",(0,0),(-1,-1),6),("TOPPADDING",(0,0),(-1,-1),4),("BOTTOMPADDING",(0,0),(-1,-1),4)]))
    return tbl
def items_table(df_items):
    disp=df_items.copy()
    if not disp.empty:
        disp["Explanation"] = [Paragraph(str(x), style_expl) for x in disp["Explanation"]]
        disp["Unit Price (USD)"]=disp["Unit Price (USD)"].map(fmt_money)
        disp["Qty"]=disp["Qty"].map(lambda x: f"{int(x)}" if isinstance(x,(int,np.integer)) or (isinstance(x,float) and x.is_integer()) else str(x))
        disp["Amount (USD)"]=disp["Amount (USD)"].map(fmt_money)
    data=[["Code","Explanation","Unit Price (USD)","Qty","Amount (USD)"]]+disp.values.tolist()
    tbl=Table(data, colWidths=[18*mm, 60*mm, 30*mm, 15*mm, 32*mm], repeatRows=1, hAlign="CENTER")
    tbl.setStyle(TableStyle([("GRID",(0,0),(-1,-1),0.5,colors.black),("BACKGROUND",(0,0),(-1,0),colors.HexColor("#F2F2F2")),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("ALIGN",(2,1),(2,-1),"RIGHT"),("ALIGN",(3,1),(3,-1),"RIGHT"),("ALIGN",(4,1),(4,-1),"RIGHT"),("VALIGN",(0,0),(-1,-1),"TOP"),("BOTTOMPADDING",(0,0),(-1,0),6),("TOPPADDING",(0,0),(-1,0),6)]))
    return tbl
def total_right_block(amount):
    left_w = max(0, AVAILABLE_W - 70*mm)
    text = Paragraph(f"<b>Total Invoice (USD): {fmt_money(amount)}</b>", style_normal)
    tbl = Table([["", text]], colWidths=[left_w, 70*mm], hAlign="LEFT")
    tbl.setStyle(TableStyle([("ALIGN",(1,0),(1,0),"RIGHT"),("VALIGN",(0,0),(-1,-1),"MIDDLE")]))
    return tbl
def remarks_box_same_as_items(text_value):
    tbl=Table([["Remarks:"],[Paragraph(str(text_value or ""), style_val)]], colWidths=[160*mm], hAlign="CENTER")
    tbl.setStyle(TableStyle([("BOX",(0,0),(-1,-1),0.5,colors.black),("BACKGROUND",(0,0),(-1,0),colors.HexColor("#F7F7F7")),("FONTNAME",(0,0),(0,0),"Helvetica-Bold"),("LEFTPADDING",(0,0),(-1,-1),6),("RIGHTPADDING",(0,0),(-1,-1),6),("TOPPADDING",(0,0),(-1,-1),4),("BOTTOMPADDING",(0,0),(-1,-1),4)]))
    return tbl
def cover_page(story, sheet):
    if logo_path.exists():
        img=Image(str(logo_path)); img.drawHeight=30*mm; img.drawWidth=30*mm
        story.append(img); story.append(Spacer(1,8*mm))
    story.append(Paragraph(f"<b>{sheet} DISPATCH SERVICES FEE</b>", style_cover_big))
    story.append(Spacer(1,4*mm))
    story.append(Paragraph("SERVICE LIST", style_cover_sub))
    ai = aircraft_image_flowable(sheet)
    if ai:
        story.append(Spacer(1, 6*mm)); story.append(ai); story.append(Spacer(1, 4*mm))
def grand_total_page(story, sheet, grand_total):
    story.append(Paragraph(f"<b>{sheet} - SUMMARY</b>", ParagraphStyle("ftitle",parent=styles["Heading1"],alignment=1,fontSize=15,leading=19)))
    story.append(Spacer(1,6*mm))
    t=Table([["", "GRAND TOTAL (USD):", fmt_money(grand_total)]],colWidths=[AVAILABLE_W-100*mm, 60*mm, 40*mm], hAlign="LEFT")
    t.setStyle(TableStyle([("FONTNAME",(1,0),(2,0),"Helvetica-Bold"),("ALIGN",(2,0),(2,0),"RIGHT"),("BOX",(1,0),(2,0),0.5,colors.black),("BACKGROUND",(1,0),(2,0),colors.HexColor("#F2F2F2")),("LEFTPADDING",(1,0),(2,0),6),("RIGHTPADDING",(1,0),(2,0),6),("TOPPADDING",(0,0),(-1,0),6),("BOTTOMPADDING",(0,0),(-1,0),6)]))
    story.append(t)
def summary_page(story, sheet, rows):
    story.append(Paragraph(f"<b>{sheet} - FLIGHT SUMMARY</b>", style_h2))
    story.append(Spacer(1, 4*mm))
    CW_SUM_CALL = 32*mm; CW_SUM_REG  = 32*mm; CW_SUM_PRICE= 32*mm
    CW_SUM_ROUTE= max(40*mm, AVAILABLE_W - (CW_SUM_CALL + CW_SUM_REG + CW_SUM_PRICE))
    data = [["Call Sign","Registration","Route","Price (USD)"]]
    for call, reg, route, price, _cancel in rows:
        data.append([call, reg, Paragraph(route, style_expl), fmt_money(price)])
    tbl = Table(data, colWidths=[CW_SUM_CALL, CW_SUM_REG, CW_SUM_ROUTE, CW_SUM_PRICE], repeatRows=1, hAlign="LEFT")
    tbl.setStyle(TableStyle([("GRID",(0,0),(-1,-1),0.5,colors.black),("BACKGROUND",(0,0),(-1,0),colors.HexColor("#F2F2F2")),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("ALIGN",(3,1),(3,-1),"RIGHT"),("VALIGN",(0,0),(-1,-1),"TOP"),("BOTTOMPADDING",(0,0),(-1,0),6),("TOPPADDING",(0,0),(-1,0),6)]))
    story.append(tbl)
    if rows:
        df_sum = pd.DataFrame(rows, columns=["CALL","REG","ROUTE","PRICE","CANCEL"])
        vc = df_sum["CALL"].str.upper().value_counts()
        repeated_calls = [c for c, n in vc.items() if n > 1]
        if repeated_calls:
            story.append(Spacer(1, 6*mm))
            story.append(Paragraph("<b>Duplicate Call Sign Details</b>", style_h2))
            story.append(Spacer(1, 2*mm))
            CW_DUP_CALL  = 32*mm; CW_DUP_PRICE = 32*mm
            CW_DUP_ROUTE = max(40*mm, AVAILABLE_W - (CW_DUP_CALL + CW_DUP_PRICE))
            data2 = [["Call Sign","Route","Price (USD)"]]
            for call_key in sorted(repeated_calls):
                sub = df_sum[df_sum["CALL"].str.upper() == call_key]
                for _, r in sub.iterrows():
                    is_cancel = bool(r["CANCEL"])
                    call_cell  = Paragraph(str(r["CALL"]),   style_expl_red if is_cancel else style_expl)
                    route_cell = Paragraph(str(r["ROUTE"]), style_expl_red if is_cancel else style_expl)
                    price_cell = Paragraph(fmt_money(float(r["PRICE"])), style_price_red if is_cancel else style_val)
                    data2.append([call_cell, route_cell, price_cell])
            tbl2 = Table(data2, colWidths=[CW_DUP_CALL, CW_DUP_ROUTE, CW_DUP_PRICE], repeatRows=1, hAlign="LEFT")
            tbl2.setStyle(TableStyle([("GRID",(0,0),(-1,-1),0.5,colors.black),("BACKGROUND",(0,0),(-1,0),colors.HexColor("#F2F2F2")),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("ALIGN",(2,1),(2,-1),"RIGHT"),("VALIGN",(0,0),(-1,-1),"TOP"),("BOTTOMPADDING",(0,0),(-1,0),6),("TOPPADDING",(0,0),(-1,0),6)]))
            story.append(tbl2)
def aircraft_image_flowable(sheet):
    if not planes_dir.exists(): return None
    for ext in ("png","jpg","jpeg","webp","PNG","JPG","JPEG","WEBP"):
        p = planes_dir / f"{sheet}.{ext}"
        if p.exists():
            try:
                ir = ImageReader(str(p)); iw, ih = ir.getSize()
                max_w = AVAILABLE_W; max_h = PAGE_H * 0.45
                scale = min(max_w/iw, max_h/ih)
                w = iw * scale; h = ih * scale
                img = Image(str(p), width=w, height=h); img.hAlign = "CENTER"
                return img
            except Exception:
                return None
    return None

# Excel verilerini yükle (uygulama başlangıcında bir kere)
if not xls_path.exists():
    print("A.xlsx bulunamadı. Lütfen script ile aynı klasöre koyun.")
    sys.exit(1)
xl = pd.ExcelFile(xls_path)
all_sheets = xl.sheet_names
data_df = pd.read_excel(xls_path, sheet_name="DATA")
type_df = pd.read_excel(xls_path, sheet_name="TYPE")
type_map = {}
for col in type_df.columns:
    k=str(col).strip()
    if k in ("D","I","I-I"):
        try: type_map[k] = set(type_df[k].dropna().astype(float).astype(int).tolist())
        except: type_map[k] = set()
data_df.columns=[c.strip() for c in data_df.columns]
code_info={}
for _, r in data_df.iterrows():
    try: code=int(r["KOD"])
    except: continue
    code_info[code]={
        "desc": str(r.get("ACIKLAMA","")).strip(),
        "ALL": float(r["ALL"]) if pd.notna(r.get("ALL")) else 0.0,
        "ALAGOZ": float(r["ALAGOZ"]) if pd.notna(r.get("ALAGOZ")) else 0.0,
        "qty": {
            "D":  int(r.get("D",0)   if not pd.isna(r.get("D",0))   else 0),
            "I":  int(r.get("I",0)   if not pd.isna(r.get("I",0))   else 0),
            "I-I":int(r.get("I-I",0) if not pd.isna(r.get("I-I",0)) else 0),
        }
    }

# ======================== Flask Uygulaması ve Rotaları ========================
app = Flask(__name__)

# Flask için NumberedCanvas sınıfını tanımla
class NumberedCanvas(pdfcanvas.Canvas):
    def __init__(self, *a, **k):
        super().__init__(*a, **k)
        self._pages = []

    def showPage(self):
        self._pages.append(dict(self.__dict__))
        self._startPage()

    def _draw_border(self):
        self.setLineWidth(0.8)
        self.setStrokeColor(colors.black)
        self.rect(10*mm, 10*mm, PAGE_W - 2*10*mm, PAGE_H - 2*10*mm, stroke=1, fill=0)

    def _draw_watermark(self):
        if not (WATERMARK_ENABLED and logo_path.exists()):
            return
        self.saveState()
        try:
            self.setFillAlpha(WATERMARK_OPACITY)
            self.setStrokeAlpha(WATERMARK_OPACITY)
        except Exception:
            pass
        w = WATERMARK_WIDTH
        self.translate(PAGE_W/2.0, PAGE_H/2.0)
        self.rotate(WATERMARK_ROTATION)
        x = -w/2.0; y = -w/2.0
        self.drawImage(str(logo_path), x, y, width=w, height=w, preserveAspectRatio=True, mask='auto')
        self.restoreState()

    def save(self):
        total = len(self._pages)
        for p in self._pages:
            self.__dict__.update(p)
            self._draw_watermark()
            self._draw_border()
            self.setFont("Helvetica", 9)
            self.drawRightString(PAGE_W - RIGHT_MARGIN, 12*mm, f"Page {self._pageNumber} / {total}")
            pdfcanvas.Canvas.showPage(self)
        pdfcanvas.Canvas.save(self)


@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        sheet_name = request.form.get('sheet_name')
        pricelist = request.form.get('pricelist')
        pdf_file, pdf_filename = create_pdf(sheet_name, pricelist)
        
        # Dosyayı klasöre kaydetme
        out_dir = BASE / "out_pdf"
        out_dir.mkdir(exist_ok=True)
        pdf_path = out_dir / pdf_filename
        with open(pdf_path, 'wb') as f:
            f.write(pdf_file.getvalue())

        return redirect(url_for('index'))

    pdf_dir = BASE / "out_pdf"
    pdf_files = []
    if pdf_dir.exists():
        pdf_files = [f.name for f in pdf_dir.iterdir() if f.is_file() and f.suffix.lower() == '.pdf']

    return render_template('index.html', sheets=all_sheets, pdf_files=pdf_files)

@app.route('/download/<path:filename>')
def download_file(filename):
    pdf_dir = BASE / "out_pdf"
    return send_from_directory(pdf_dir, filename, as_attachment=True)

@app.route('/clear_pdfs', methods=['GET'])
def clear_pdfs():
    pdf_dir = BASE / "out_pdf"
    if pdf_dir.exists():
        for f in pdf_dir.iterdir():
            if f.is_file() and f.suffix.lower() == '.pdf':
                try:
                    f.unlink()  # Dosyayı sil
                except OSError as e:
                    print(f"Error: {f} - {e.strerror}")
    return redirect(url_for('index'))

def create_pdf(sheet_name, pricelist):
    """
    Excel verilerini kullanarak PDF oluşturur. 
    PDF'i bir bellek akışına yazar ve indirilmesi için döndürür.
    """
    df = pd.read_excel(xls_path, sheet_name=sheet_name)
    df.columns = [c.strip().upper() for c in df.columns]

    def _norm(v):
        if pd.isna(v): return ""
        return str(v).strip().upper()

    def _dedup_key(row):
        try:
            d = pd.to_datetime(row.get("DATE")).date().isoformat()
        except (KeyError, TypeError, ValueError):
            d = str(row.get("DATE", "")).strip()
        
        dep = _norm(row.get("DEP", ""))
        dest = _norm(row.get("DEST", row.get("ARR", "")))
        call_sign = _norm(row.get("CALL SIGN", ""))
        tescil = _norm(row.get("TESCIL", ""))
        ftype = _norm(row.get("TYPE", ""))
        
        return "|".join([d, call_sign, tescil, dep, dest, ftype])
    
    # Yeni eklenen kısım: Sıralamayı yalnızca sütunlar varsa yap
    sort_cols = ["DATE", "CALL SIGN", "TESCIL"]
    existing_cols = [c for c in sort_cols if c in df.columns]

    if existing_cols:
        if len(df):
            df = df.sort_values(existing_cols, kind="stable")
    
    if len(df):
        df["__K__"] = df.apply(_dedup_key, axis=1)
        df = (df.drop_duplicates(subset=["__K__"], keep="first")
              .drop(columns=["__K__"])
             )
    
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4,
                            leftMargin=LEFT_MARGIN, rightMargin=RIGHT_MARGIN,
                            topMargin=TOP_MARGIN, bottomMargin=BOTTOM_MARGIN)
    story = []
    
    cover_page(story, sheet_name)
    story.append(PageBreak())

    grand_total = 0.0
    summary_rows = []

    for _, row in df.iterrows():
        if pd.isna(row.get("DATE")) or pd.isna(row.get("CALL SIGN")):
            continue
        date_val = pd.to_datetime(row["DATE"]).date()
        call = str(row.get("CALL SIGN","")).strip()
        reg  = str(row.get("TESCIL","")).strip()
        dep  = str(row.get("DEP","")).strip()
        dest = str(row.get("DEST", row.get("ARR",""))).strip()
        ftype= str(row.get("TYPE","")).strip()
        ref  = rand_reference()
        route_text = f"{dep} -> {dest}" if dest else dep
        inv = build_invoice_lines(row, price_col=pricelist)
        if inv is None or inv.empty:
            continue
        total_amt = float(inv["Amount (USD)"].sum())
        remarks_text = ""
        if "REMARKS" in df.columns and pd.notna(row.get("REMARKS","")):
            remarks_text = str(row.get("REMARKS","")).strip()

        service_header(story)
        story.append( info_table({
            "date": date_val.isoformat(),
            "call": call,
            "reg":  reg,
            "route": route_text,
            "type": ftype,
            "ref":  ref,
        }) )
        story.append(Spacer(1, 6*mm))
        story.append( items_table(inv) )
        story.append(Spacer(1, 3*mm))
        story.append( total_right_block(total_amt) )
        story.append(Spacer(1, 4*mm))
        story.append( remarks_box_same_as_items(remarks_text) )
        cancel_flag = _is_cancelled(row.get("CANCEL", 0))
        summary_rows.append((call, reg, route_text, total_amt, cancel_flag))
        grand_total += total_amt
        story.append(PageBreak())

    if story and isinstance(story[-1], PageBreak): story.pop()
    story.append(PageBreak())
    summary_page(story, sheet_name, summary_rows)
    story.append(PageBreak())
    grand_total_page(story, sheet_name, grand_total)

    doc.build(story, canvasmaker=NumberedCanvas)
    
    pdf_filename = f"{sheet_name}_Services.pdf"
    buffer.seek(0)
    return buffer, pdf_filename

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)