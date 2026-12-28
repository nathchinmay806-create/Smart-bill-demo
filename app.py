import io,re
from pathlib import Path
from datetime import datetime
import streamlit as st, fitz, pytesseract
from PIL import Image,ImageOps,ImageEnhance,ImageFilter
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="SmartBill",page_icon="📄")
st.title("📄 SmartBill — Bill to Excel")
st.write("Upload bill photos or PDFs and download an organized Excel workbook.")
files=st.file_uploader("Choose bill photos or PDFs",type=["pdf","png","jpg","jpeg","tif","tiff","bmp","webp"],accept_multiple_files=True)
st.caption("Pilot limits: 10 files per run, 15 MB per file, 30 pages per PDF.")

def ocr(im):
    im=ImageOps.exif_transpose(im).convert("L")
    if im.width<1800:
        k=1800/im.width; im=im.resize((int(im.width*k),int(im.height*k)))
    im=ImageEnhance.Contrast(ImageOps.autocontrast(im)).enhance(1.5).filter(ImageFilter.SHARPEN)
    return pytesseract.image_to_string(im,config="--oem 3 --psm 6")
def read(f):
    data=f.getvalue(); ext=Path(f.name).suffix.lower(); out=[]
    if ext==".pdf":
        doc=fitz.open(stream=data,filetype="pdf")
        if len(doc)>30: raise ValueError("PDF exceeds 30-page limit")
        for n,p in enumerate(doc,1):
            pix=p.get_pixmap(matrix=fitz.Matrix(2,2),alpha=False)
            im=Image.open(io.BytesIO(pix.tobytes("png")))
            txt=p.get_text("text").strip()
            if len(txt)<30: txt=ocr(im)
            out.append((n,txt))
    else: out=[(1,ocr(Image.open(io.BytesIO(data))))]
    return out
def pick(patterns,t):
    for p in patterns:
        m=re.search(p,t,re.I|re.M)
        if m:return re.sub(r"\\s+"," ",m.group(1)).strip(" :#-")
    return ""
def meta(t,name):
    supplier=next((re.sub(r"\\s+"," ",x).strip()[:100] for x in t.splitlines() if len(x.strip())>3 and not re.search(r"invoice|tax invoice|bill no|gstin|date|original|duplicate",x,re.I)),"")
    return [name,
      pick([r"(?:invoice\\s*date|bill\\s*date|date)\\s*[:#-]?\\s*([0-3]?\\d[./-][01]?\\d[./-](?:20)?\\d{2})",r"\\b(\\d{1,2}[./-]\\d{1,2}[./-]20\\d{2})\\b"],t),
      pick([r"(?:invoice|bill|inv\\.?)\\s*(?:no\\.?|number|#)\\s*[:#-]?\\s*([A-Z0-9/-]{3,})"],t),
      supplier,pick([r"\\b([0-9]{2}[A-Z]{5}[0-9]{4}[A-Z][A-Z0-9]Z[A-Z0-9])\\b"],t),
      pick([r"(?:grand\\s*total|net\\s*amount|invoice\\s*value|total\\s*amount|amount\\s*payable|bill\\s*total)\\s*[:₹Rs.\\s]*([0-9,]+(?:\\.\\d{1,2})?)"],t)]
def make(records):
    wb=Workbook(); a=wb.active;a.title="Bills"
    heads=["Source file","Date (check)","Invoice number (check)","Supplier / issuer (check)","GSTIN (check)","Total amount (check)","Pages","Review status"];a.append(heads)
    b=wb.create_sheet("Line items - review");b.append(["Source file","Page","OCR line / possible item","Review status"])
    c=wb.create_sheet("OCR text");c.append(["Source file","Page","Recognized text"])
    for name,pages,m in records:
        a.append(m+[len(pages),"CHECK OCR BEFORE USING"])
        for pg,txt in pages:
            for line in txt.splitlines():
                line=re.sub(r"\\s+"," ",line).strip()
                if line:
                    c.append([name,pg,line])
                    if len(line)>2 and re.search(r"\\d",line):b.append([name,pg,line,"VERIFY"])
    for sh in wb.worksheets:
        sh.freeze_panes="A2";sh.auto_filter.ref=sh.dimensions
        for cell in sh[1]:
            cell.font=Font(bold=True,color="FFFFFF");cell.fill=PatternFill("solid",fgColor="244062")
        for col in sh.columns:
            sh.column_dimensions[get_column_letter(col[0].column)].width=min(max(max(len(str(x.value or "")) for x in col[:150])+2,14),45)
    out=io.BytesIO();wb.save(out);out.seek(0);return out

if files and st.button("Convert bills to Excel",type="primary",use_container_width=True):
    if len(files)>10: st.error("Please upload no more than 10 files at once.")
    else:
        records=[]; errors=[]
        bar=st.progress(0)
        for i,f in enumerate(files):
            try:
                if f.size>15*1024*1024: raise ValueError("File exceeds 15 MB")
                pages=read(f);records.append((f.name,pages,meta("\\n".join(x[1] for x in pages),f.name)))
            except Exception as e:errors.append(f"{f.name}: {str(e)[:120]}")
            bar.progress((i+1)/len(files))
        if records:
            data=make(records)
            st.success(f"Processed {len(records)} document(s).")
            st.download_button("⬇ Download Excel",data=data,file_name=f"SmartBill_{datetime.now():%Y%m%d_%H%M%S}.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",use_container_width=True)
            st.warning("OCR can make mistakes. Verify names, dates, GSTINs, quantities, batch numbers, expiry dates, rates and totals against the original bills.")
        if errors:st.error("\\n".join(errors))
with st.expander("Privacy and accuracy"):
    st.write("This is a pilot demonstration. Files are processed by the hosting provider. Do not upload confidential customer invoices until hosting privacy and retention terms are reviewed. This app has no login, subscription billing or customer-specific storage.")
