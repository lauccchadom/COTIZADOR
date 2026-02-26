import os
import re
import zipfile
import pandas as pd
from tkinter import *
from tkinter import messagebox

BASE_PATH     = r"C:\Users\lauta\Desktop\OFERTA"
TEMPLATE_PATH = os.path.join(BASE_PATH, "Formularios")
EXCEL_PATH    = os.path.join(BASE_PATH, "data.xlsx")
OUTPUT_WORD   = os.path.join(BASE_PATH, "output_word")
OUTPUT_PDF    = os.path.join(BASE_PATH, "output_pdf")

os.makedirs(OUTPUT_WORD, exist_ok=True)
os.makedirs(OUTPUT_PDF, exist_ok=True)


# ── Data ──────────────────────────────────────────────────────────────────────

def load_data(form_name):
    xl = pd.ExcelFile(EXCEL_PATH)
    if form_name not in xl.sheet_names:
        return {}
    df = pd.read_excel(EXCEL_PATH, sheet_name=form_name)
    data = dict(zip(df["field_name"], df["value"]))
    return {k: ("" if pd.isna(v) else str(v)) for k, v in data.items()}


# ── XML helpers ───────────────────────────────────────────────────────────────

def xml_escape(t):
    return t.replace("&","&amp;").replace("<","&lt;").replace(">","&gt;").replace('"',"&quot;")

def strip_proof_errors(xml):
    """Remove <w:proofErr .../> — these split runs without adding text."""
    return re.sub(r'<w:proofErr[^/]*/>', '', xml)

def fix_split_runs(para_xml, data):
    """
    Collect all <w:t> text in a paragraph, do replacements, then
    redistribute: full text into first run, empty the rest.
    Handles both {{key}} and [key] delimiters.
    """
    # Must match <w:t> or <w:t ...> but NOT <w:tab or <w:tabs
    pieces = re.findall(r'(<w:t(?= |>)[^>]*>)(.*?)(</w:t>)', para_xml, re.DOTALL)
    if not pieces:
        return para_xml

    full_text = "".join(p[1] for p in pieces)
    new_text  = full_text
    replaced  = False

    for key, value in data.items():
        for o, c in [('{{','}}'), ('[',']')]:
            ph = o + key + c
            if ph in new_text:
                new_text = new_text.replace(ph, value)
                replaced = True

    if not replaced:
        return para_xml

    result = para_xml
    tokens = []
    for open_tag, content, close_tag in pieces:
        token = f"__WT{len(tokens)}__"
        tokens.append((open_tag, content, close_tag, token))
        result = result.replace(open_tag + content + close_tag, token, 1)

    for i, (open_tag, _, close_tag, token) in enumerate(tokens):
        val = xml_escape(new_text) if i == 0 else ""
        result = result.replace(token, open_tag + val + close_tag, 1)

    return result


def replace_text_placeholders(xml, data):
    """Three-pass replacement: strip noise → simple → split-run paragraph fix."""
    xml = strip_proof_errors(xml)

    # Pass 1: simple replace (single-run placeholders)
    for key, value in data.items():
        for o, c in [('{{','}}'), ('[',']')]:
            ph = o + key + c
            if ph in xml:
                xml = xml.replace(ph, xml_escape(value))

    # Pass 2: split-run paragraph fix
    xml = re.sub(
        r'<w:p[ >].*?</w:p>',
        lambda m: fix_split_runs(m.group(), data),
        xml, flags=re.DOTALL
    )
    return xml


# ── Image embedding ───────────────────────────────────────────────────────────

def _pic_xml(rid, cx, cy):
    """Minimal picture XML shared by both inline and floating variants."""
    return (
        f'<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        f'<pic:nvPicPr>'
        f'<pic:cNvPr id="9910" name="imagen_entidad"/>'
        f'<pic:cNvPicPr><a:picLocks noChangeAspect="1"/></pic:cNvPicPr>'
        f'</pic:nvPicPr>'
        f'<pic:blipFill>'
        f'<a:blip r:embed="{rid}" '
        f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>'
        f'<a:stretch><a:fillRect/></a:stretch>'
        f'</pic:blipFill>'
        f'<pic:spPr>'
        f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f'</pic:spPr>'
        f'</pic:pic>'
    )


def _graphic_xml(rid, cx, cy):
    return (
        f'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        f'{_pic_xml(rid, cx, cy)}'
        f'</a:graphicData>'
        f'</a:graphic>'
    )


def build_floating_anchor(pos_h, pos_v, cx, cy, rid):
    """Floating (anchored) image — replaces a textbox anchor in headers."""
    return (
        f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'relativeHeight="251660800" behindDoc="1" locked="0" layoutInCell="1" '
        f'allowOverlap="1" wp14:anchorId="59E05FB8" wp14:editId="50AA37A6">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>{pos_h}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>{pos_v}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:wrapNone/>'
        f'<wp:docPr id="9910" name="imagen_entidad"/>'
        f'<wp:cNvGraphicFramePr>'
        f'<a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/>'
        f'</wp:cNvGraphicFramePr>'
        f'{_graphic_xml(rid, cx, cy)}'
        f'<wp14:sizeRelH relativeFrom="margin"><wp14:pctWidth>0</wp14:pctWidth></wp14:sizeRelH>'
        f'<wp14:sizeRelV relativeFrom="margin"><wp14:pctHeight>0</wp14:pctHeight></wp14:sizeRelV>'
        f'</wp:anchor>'
    )


def build_inline_drawing(cx, cy, rid):
    """Inline image — replaces a {{imagen_entidad}} text run in body paragraphs."""
    return (
        f'<w:drawing>'
        f'<wp:inline distT="0" distB="0" distL="0" distR="0">'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:docPr id="9911" name="imagen_entidad"/>'
        f'<wp:cNvGraphicFramePr>'
        f'<a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/>'
        f'</wp:cNvGraphicFramePr>'
        f'{_graphic_xml(rid, cx, cy)}'
        f'</wp:inline>'
        f'</w:drawing>'
    )


def _add_image_to_zip(zip_files, rels_path, image_path, media_name="imagen_entidad"):
    """Add image bytes to zip and a new relationship. Returns new rId."""
    ext_file = os.path.splitext(image_path)[1].lower()
    media_zip_path = f"word/media/{media_name}{ext_file}"
    with open(image_path, "rb") as f:
        zip_files[media_zip_path] = f.read()

    rels_xml = zip_files.get(rels_path, b"").decode("utf-8")
    used_ids = set(re.findall(r'Id="(rId\d+)"', rels_xml))
    rid_num  = 10
    while f"rId{rid_num}" in used_ids:
        rid_num += 1
    new_rid = f"rId{rid_num}"

    new_rel = (f'<Relationship Id="{new_rid}" '
               f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
               f'Target="media/{media_name}{ext_file}"/>')
    rels_xml = rels_xml.replace("</Relationships>", new_rel + "</Relationships>")
    zip_files[rels_path] = rels_xml.encode("utf-8")
    return zip_files, new_rid


def swap_imagen_entidad(zip_files, image_path):
    """
    Detect where {{imagen_entidad}} or [imagen_entidad] lives and replace it:
      - Floating textbox anchor in header  → floating image anchor (form 01 style)
      - Inline text run in body            → inline <w:drawing>  (form 02 style)
    """
    if not image_path or not os.path.exists(image_path):
        return zip_files

    # ── Case 1: floating textbox anchor in header ──────────────────────────
    header_xml = zip_files.get("word/header1.xml", b"").decode("utf-8")
    for m in re.finditer(r'<wp:anchor\b.*?</wp:anchor>', header_xml, re.DOTALL):
        if 'imagen_entidad' in m.group():
            old_anchor = m.group()
            pos_h = re.search(r'<wp:positionH[^>]*>.*?<wp:posOffset>(-?\d+)</wp:posOffset>', old_anchor, re.DOTALL)
            pos_v = re.search(r'<wp:positionV[^>]*>.*?<wp:posOffset>(-?\d+)</wp:posOffset>', old_anchor, re.DOTALL)
            ext   = re.search(r'<wp:extent cx="(\d+)" cy="(\d+)"', old_anchor)
            pos_h = pos_h.group(1) if pos_h else "579120"
            pos_v = pos_v.group(1) if pos_v else "327660"
            cx    = ext.group(1)   if ext   else "1188720"
            cy    = ext.group(2)   if ext   else "792480"

            zip_files, new_rid = _add_image_to_zip(
                zip_files, "word/_rels/header1.xml.rels", image_path)
            new_anchor = build_floating_anchor(pos_h, pos_v, cx, cy, new_rid)
            header_xml = header_xml.replace(old_anchor, new_anchor)
            zip_files["word/header1.xml"] = header_xml.encode("utf-8")
            return zip_files  # done

    # ── Case 2: inline text in body ────────────────────────────────────────
    doc_xml = zip_files.get("word/document.xml", b"").decode("utf-8")
    clean   = re.sub(r'<w:proofErr[^/]*/>', '', doc_xml)

    for ph in ['{{imagen_entidad}}', '[imagen_entidad]']:
        if ph not in clean:
            continue
        # Replace the entire <w:r>...<w:t>{{imagen_entidad}}</w:t>...</w:r>
        # with a run containing an inline drawing
        cx, cy = "1188720", "792480"  # ~2cm × 1.4cm
        zip_files, new_rid = _add_image_to_zip(
            zip_files, "word/_rels/document.xml.rels", image_path)
        drawing = build_inline_drawing(cx, cy, new_rid)
        new_run = f'<w:r>{drawing}</w:r>'
        # Pattern: match run without crossing run boundaries in rPr
        run_pattern = (r'<w:r(?:\s[^>]*)?>(?:<w:rPr>(?:(?!<w:rPr>).)*?</w:rPr>)?'
                       r'<w:t(?= |>)[^>]*>' + re.escape(ph) + r'</w:t></w:r>')
        new_clean, n = re.subn(run_pattern, new_run, clean, flags=re.DOTALL)
        if n == 0:
            # Fallback: just replace the text node content
            new_clean = clean.replace(ph, drawing)
        zip_files["word/document.xml"] = new_clean.encode("utf-8")
        return zip_files

    return zip_files


def resolve_image_path(value):
    """Accept absolute path or bare filename (looked up in BASE_PATH/imagen entidad/)."""
    if not value:
        return None
    if os.path.isabs(value) and os.path.exists(value):
        return value
    candidate = os.path.join(BASE_PATH, "imagen entidad", value)
    if os.path.exists(candidate):
        return candidate
    return None


# ── Core processor ────────────────────────────────────────────────────────────

def process_form(form_name):
    template_file = os.path.join(TEMPLATE_PATH, form_name + ".docx")
    if not os.path.exists(template_file):
        return f"✖ {form_name}: plantilla no encontrada"

    data = load_data(form_name)

    referencia = data.get("referencia_proceso", "SIN_REF") or "SIN_REF"
    safe_ref   = re.sub(r'[\\/:*?"<>|]', '_', referencia)
    output_word = os.path.join(OUTPUT_WORD, f"{form_name}_{safe_ref}.docx")
    output_pdf  = os.path.join(OUTPUT_PDF,  f"{form_name}_{safe_ref}.pdf")
    tmp_file    = output_word + ".tmp"

    # Load all zip entries into memory
    with zipfile.ZipFile(template_file, 'r') as zin:
        zip_files = {item.filename: zin.read(item.filename) for item in zin.infolist()}
        zip_info  = {item.filename: item                    for item in zin.infolist()}

    # ── Step 1: embed imagen_entidad (replace textbox anchor with image anchor)
    imagen_value = data.get("imagen_entidad", "")
    image_path   = resolve_image_path(imagen_value)
    zip_files    = swap_imagen_entidad(zip_files, image_path)

    # Remove imagen_entidad from text-replacement data (already handled above)
    text_data = {k: v for k, v in data.items() if k != "imagen_entidad"}

    # ── Step 2: text replacement in all XML files
    for fname in list(zip_files.keys()):
        if fname.endswith(".xml") or fname.endswith(".rels"):
            try:
                xml = zip_files[fname].decode("utf-8")
                xml = replace_text_placeholders(xml, text_data)
                zip_files[fname] = xml.encode("utf-8")
            except Exception:
                pass

    # ── Step 3: write output docx
    with zipfile.ZipFile(tmp_file, 'w', zipfile.ZIP_DEFLATED) as zout:
        for fname, info in zip_info.items():
            zout.writestr(info, zip_files.get(fname, b""))
        for fname in zip_files:          # new files (added images etc.)
            if fname not in zip_info:
                zout.writestr(fname, zip_files[fname])

    os.replace(tmp_file, output_word)

    # ── Step 4: PDF conversion
    try:
        from docx2pdf import convert
        convert(output_word, output_pdf)
        pdf_status = "✔ PDF generado"
    except Exception as e:
        pdf_status = f"⚠ PDF falló: {e}"

    return f"✔ {form_name} → {referencia}  |  {pdf_status}"


# ── UI ────────────────────────────────────────────────────────────────────────

def clean_form_label(form_name):
    """Hide leading numeric prefixes in UI labels (e.g. '01 - FORM' -> 'FORM')."""
    return re.sub(r'^\s*\d+[\s._\-)]*', '', form_name).strip() or form_name


def parse_order(value):
    """Parse UI order value. Empty/invalid values go last."""
    txt = value.strip()
    if not txt:
        return 10**9
    try:
        n = int(txt)
        return n if n >= 0 else 10**9
    except ValueError:
        return 10**9

def generate_selected():
    selected = []
    for form_name, vars_set in form_controls.items():
        if vars_set["checked"].get() == 1:
            selected.append((parse_order(vars_set["order"].get()), form_name))

    if not selected:
        messagebox.showwarning("Nada seleccionado", "Selecciona al menos un formulario.")
        return

    selected.sort(key=lambda x: (x[0], clean_form_label(x[1]).lower()))
    ordered_forms = [form_name for _, form_name in selected]
    results = [process_form(form_name) for form_name in ordered_forms]
    messagebox.showinfo("Resumen", "\n".join(results))

def select_all():
    for vars_set in form_controls.values():
        vars_set["checked"].set(1)

def deselect_all():
    for vars_set in form_controls.values():
        vars_set["checked"].set(0)


root = Tk()
root.title("Generador de Documentos de Licitación")
root.geometry("720x680")

Label(root, text="Seleccionar Formularios", font=("Arial", 14, "bold")).pack(pady=12)
Label(root, text="Asigna un número en 'Orden' para definir el procesamiento.", fg="#444444").pack()

frame = Frame(root)
frame.pack(fill="both", expand=True, padx=20)

header = Frame(frame)
header.pack(fill="x", pady=(6, 2))
Label(header, text="Seleccionar", font=("Arial", 10, "bold"), width=12, anchor="w").grid(row=0, column=0, sticky="w")
Label(header, text="Formulario", font=("Arial", 10, "bold"), anchor="w").grid(row=0, column=1, sticky="w")
Label(header, text="Orden", font=("Arial", 10, "bold"), width=8).grid(row=0, column=2)

form_controls = {}
if os.path.exists(TEMPLATE_PATH):
    templates = sorted(f.replace(".docx","") for f in os.listdir(TEMPLATE_PATH) if f.endswith(".docx"))
else:
    templates = []
    Label(frame, text="⚠ Carpeta de plantillas no encontrada", fg="red").pack()

for idx, form in enumerate(templates, start=1):
    row = Frame(frame)
    row.pack(fill="x", pady=2)

    checked_var = IntVar()
    order_var = StringVar(value=str(idx))

    Checkbutton(row, variable=checked_var).grid(row=0, column=0, padx=(2, 10), sticky="w")
    Label(row, text=clean_form_label(form), anchor="w").grid(row=0, column=1, sticky="w")
    Entry(row, textvariable=order_var, width=8, justify="center").grid(row=0, column=2, padx=(8, 0))

    row.grid_columnconfigure(1, weight=1)
    form_controls[form] = {"checked": checked_var, "order": order_var}

bf = Frame(root)
bf.pack(pady=12)
Button(bf, text="Seleccionar todo",   command=select_all,   width=16).grid(row=0, column=0, padx=6)
Button(bf, text="Deseleccionar todo", command=deselect_all, width=16).grid(row=0, column=1, padx=6)

Button(root, text="Generar Formularios Seleccionados",
       command=generate_selected,
       bg="#1a7a1a", fg="white", font=("Arial", 11, "bold"), width=32).pack(pady=8)

root.mainloop()
