#!/usr/bin/env python3
"""
Converte una relazione RTF (Sismicad) in DOCX e PDF con prima pagina,
intestazioni e sommario personalizzati.

Uso: python converti_relazione.py [config.json]

Lo script mostra i file RTF disponibili, l'utente sceglie quale processare
e inserisce la descrizione (parte variabile di oggetto e intestazione).
"""

import json
import os
import subprocess
import sys
import tempfile
import time
import uuid
import zipfile
from copy import deepcopy
from xml.etree import ElementTree as ET

SOFFICE = r'C:\Program Files\LibreOffice\program\soffice.exe'

NSMAP = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'w14': 'http://schemas.microsoft.com/office/word/2010/wordml',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}
for prefix, uri in NSMAP.items():
    ET.register_namespace(prefix, uri)

EXTRA_NS = {
    'wpc': 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas',
    'cx': 'http://schemas.microsoft.com/office/drawing/2014/chartex',
    'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'o': 'urn:schemas-microsoft-com:office:office',
    'm': 'http://schemas.openxmlformats.org/officeDocument/2006/math',
    'v': 'urn:schemas-microsoft-com:vml',
    'wp14': 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'w10': 'urn:schemas-microsoft-com:office:word',
    'w15': 'http://schemas.microsoft.com/office/word/2012/wordml',
    'w16cex': 'http://schemas.microsoft.com/office/word/2018/wordml/cex',
    'w16cid': 'http://schemas.microsoft.com/office/word/2016/wordml/cid',
    'w16': 'http://schemas.microsoft.com/office/word/2018/wordml',
    'w16se': 'http://schemas.microsoft.com/office/word/2015/wordml/symex',
    'wpg': 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
    'wpi': 'http://schemas.microsoft.com/office/word/2010/wordprocessingInk',
    'wne': 'http://schemas.microsoft.com/office/word/2006/wordml',
    'wps': 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
    'aink': 'http://schemas.microsoft.com/office/drawing/2016/ink',
    'am3d': 'http://schemas.microsoft.com/office/drawing/2017/model3d',
    'oel': 'http://schemas.microsoft.com/office/2019/extlst',
    'cx1': 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex',
    'cx2': 'http://schemas.microsoft.com/office/drawing/2015/10/21/chartex',
    'cx3': 'http://schemas.microsoft.com/office/drawing/2016/5/9/chartex',
    'cx4': 'http://schemas.microsoft.com/office/drawing/2016/5/10/chartex',
    'cx5': 'http://schemas.microsoft.com/office/drawing/2016/5/11/chartex',
    'cx6': 'http://schemas.microsoft.com/office/drawing/2016/5/12/chartex',
    'cx7': 'http://schemas.microsoft.com/office/drawing/2016/5/13/chartex',
    'cx8': 'http://schemas.microsoft.com/office/drawing/2016/5/14/chartex',
    'w16du': 'http://schemas.microsoft.com/office/word/2023/wordml/word16du',
    'w16sdtdh': 'http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash',
    'w16sdtfl': 'http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock',
}
for prefix, uri in EXTRA_NS.items():
    ET.register_namespace(prefix, uri)

W = NSMAP['w']


def wn(tag):
    return f'{{{W}}}{tag}'


def load_config(path):
    with open(path, 'r', encoding='utf-8') as f:
        return json.load(f)


def convert_rtf_to_docx(rtf_path, output_dir):
    cmd = [SOFFICE, '--headless', '--convert-to', 'docx', '--outdir', output_dir, rtf_path]
    result = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    if result.returncode != 0:
        print(f"  ERRORE conversione RTF->DOCX: {result.stderr}")
        return None
    base = os.path.splitext(os.path.basename(rtf_path))[0]
    docx_path = os.path.join(output_dir, base + '.docx')
    return docx_path if os.path.exists(docx_path) else None


def kill_libreoffice():
    """Termina tutti i processi LibreOffice residui."""
    for proc_name in ('soffice.bin', 'soffice.exe'):
        subprocess.run(['taskkill', '/f', '/im', proc_name],
                       capture_output=True, timeout=10)
    time.sleep(2)


def convert_docx_to_pdf(docx_path, output_dir):
    """Converte DOCX in PDF con compressione immagini e TOC rigenerato via LibreOffice UNO."""
    base = os.path.splitext(os.path.basename(docx_path))[0]
    pdf_path = os.path.join(output_dir, base + '.pdf')

    LO_PYTHON = r'C:\Program Files\LibreOffice\program\python.exe'

    # Pipe name univoco per evitare conflitti
    pipename = f'lopipe_{uuid.uuid4().hex[:8]}'

    # Script UNO client: solo export PDF con compressione
    # I bookmark _Toc* sono gia' stati iniettati nell'XML dal nostro script
    uno_client = f'''
import sys, os, traceback

input_path = sys.argv[1]
output_path = sys.argv[2]

try:
    import uno
    from com.sun.star.beans import PropertyValue

    localContext = uno.getComponentContext()
    resolver = localContext.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", localContext)

    ctx = resolver.resolve(
        "uno:pipe,name={pipename};urp;StarOffice.ComponentContext")
    smgr = ctx.ServiceManager
    desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
    print("Connesso a LibreOffice OK")

    input_url = "file:///" + input_path.replace(os.sep, "/")

    doc = desktop.loadComponentFromURL(input_url, "_blank", 0, ())
    print("Documento caricato OK")

    # Aggiorna tutti i campi (PAGEREF risolve grazie ai bookmark iniettati)
    try:
        doc.getTextFields().refresh()
        print("Campi aggiornati")
    except Exception:
        pass

    # Elimina PDF esistente
    if os.path.exists(output_path):
        os.remove(output_path)

    # Scrivi su file temporaneo poi sposta (evita errori su file bloccato)
    temp_dir = os.path.dirname(output_path)
    temp_pdf = os.path.join(temp_dir, "_temp_export.pdf")
    temp_url = "file:///" + temp_pdf.replace(os.sep, "/")
    if os.path.exists(temp_pdf):
        os.remove(temp_pdf)

    fd = []
    for name, val in [("Quality", 70), ("ReduceImageResolution", True),
                       ("MaxImageResolution", 150), ("UseLosslessCompression", False)]:
        p = PropertyValue()
        p.Name = name
        p.Value = val
        fd.append(p)

    props = []
    p1 = PropertyValue()
    p1.Name = "FilterName"
    p1.Value = "writer_pdf_Export"
    props.append(p1)
    p2 = PropertyValue()
    p2.Name = "FilterData"
    p2.Value = uno.Any("[]com.sun.star.beans.PropertyValue", tuple(fd))
    props.append(p2)

    doc.storeToURL(temp_url, tuple(props))
    doc.close(True)

    # Sposta temp -> destinazione finale
    if os.path.exists(temp_pdf):
        if os.path.exists(output_path):
            os.remove(output_path)
        os.rename(temp_pdf, output_path)

    print("PDF esportato OK")

except Exception:
    traceback.print_exc()
    sys.exit(1)
'''
    script_path = os.path.join(tempfile.gettempdir(), '_lo_uno_client.py')
    with open(script_path, 'w', encoding='utf-8') as f:
        f.write(uno_client)

    abs_docx = os.path.abspath(docx_path)
    abs_pdf = os.path.abspath(pdf_path)

    lo_proc = None
    try:
        # Termina eventuali processi LibreOffice residui
        kill_libreoffice()

        # Avvia listener LibreOffice con pipe
        lo_proc = subprocess.Popen([
            SOFFICE, '--headless', '--invisible', '--nocrashreport',
            '--nodefault', '--nofirststartwizard', '--nologo', '--norestore',
            f'--accept=pipe,name={pipename};urp;StarOffice.ServiceManager'
        ], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

        time.sleep(5)  # Attendi che LO sia pronto

        # Esegui lo script UNO client
        result = subprocess.run(
            [LO_PYTHON, script_path, abs_docx, abs_pdf],
            capture_output=True, text=True, timeout=180
        )

        if result.stdout:
            print(f"  UNO: {result.stdout.strip()}")
        if result.stderr:
            print(f"  UNO errori: {result.stderr.strip()}")

        if result.returncode == 0 and os.path.exists(pdf_path):
            return pdf_path
        else:
            print(f"  UNO returncode: {result.returncode}")

    except Exception as e:
        print(f"  Eccezione UNO: {e}")

    finally:
        if lo_proc:
            try:
                lo_proc.terminate()
                lo_proc.wait(timeout=10)
            except Exception:
                pass
        # Pulisci processi LO residui
        kill_libreoffice()

    # Fallback: conversione semplice (senza compressione ne' TOC aggiornato)
    print("  Fallback: conversione PDF semplice...")
    cmd = [SOFFICE, '--headless', '--convert-to', 'pdf', '--outdir', output_dir, docx_path]
    subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    return pdf_path if os.path.exists(pdf_path) else None


def get_para_style(para):
    pPr = para.find(wn('pPr'))
    if pPr is not None:
        pStyle = pPr.find(wn('pStyle'))
        if pStyle is not None:
            return pStyle.get(wn('val'))
    return None


def get_para_text(para):
    texts = []
    for t in para.findall(f'.//{wn("t")}'):
        if t.text:
            texts.append(t.text)
    return ''.join(texts)


# --- Costruzione prima pagina ---

def make_paragraph(text, align='left', bold_prefix=None, font='Times New Roman',
                   sz=24, sz_prefix=None):
    p = ET.Element(wn('p'))
    pPr = ET.SubElement(p, wn('pPr'))
    jc = ET.SubElement(pPr, wn('jc'))
    jc.set(wn('val'), align)
    rPr_p = ET.SubElement(pPr, wn('rPr'))
    rFonts_p = ET.SubElement(rPr_p, wn('rFonts'))
    for attr in ('ascii', 'eastAsia', 'hAnsi', 'cs'):
        rFonts_p.set(wn(attr), font)
    ET.SubElement(rPr_p, wn('sz')).set(wn('val'), str(sz))
    ET.SubElement(rPr_p, wn('szCs')).set(wn('val'), '24')
    ET.SubElement(rPr_p, wn('lang')).set(wn('val'), 'it')

    def add_run(parent, run_text, bold=False, run_sz=None):
        r = ET.SubElement(parent, wn('r'))
        rPr = ET.SubElement(r, wn('rPr'))
        rF = ET.SubElement(rPr, wn('rFonts'))
        for attr in ('ascii', 'eastAsia', 'hAnsi', 'cs'):
            rF.set(wn(attr), font)
        if bold:
            ET.SubElement(rPr, wn('b'))
        ET.SubElement(rPr, wn('sz')).set(wn('val'), str(run_sz or sz))
        ET.SubElement(rPr, wn('szCs')).set(wn('val'), '24')
        ET.SubElement(rPr, wn('lang')).set(wn('val'), 'it')
        t = ET.SubElement(r, wn('t'))
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        t.text = run_text

    if bold_prefix:
        add_run(p, bold_prefix, bold=True, run_sz=sz_prefix)
        add_run(p, text)
    elif text:
        add_run(p, text)
    return p


def build_first_page(luogo, data, oggetto, committente):
    return [
        make_paragraph(f"{luogo}, {data}", align='right', sz=22),
        make_paragraph(''),
        make_paragraph(oggetto, align='left', bold_prefix='Oggetto: ', sz=24, sz_prefix=24),
        make_paragraph(''),
        make_paragraph(committente, align='left', bold_prefix='Committente: ', sz=22, sz_prefix=22),
    ]


# --- Fix sommario ---

def fix_toc_formatting(sdt_content):
    """Corregge font '0' e rimuove webHidden dalle voci del sommario."""
    FONT_FIX = 'Arial'
    for p in sdt_content.findall(wn('p')):
        # Fix font nel paragrafo rPr
        pPr = p.find(wn('pPr'))
        if pPr is not None:
            p_rPr = pPr.find(wn('rPr'))
            if p_rPr is not None:
                for rf in p_rPr.findall(wn('rFonts')):
                    for attr in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
                        val = rf.get(wn(attr))
                        if val == '0':
                            rf.set(wn(attr), FONT_FIX)

        # Fix in tutti i run (dentro hyperlink e direttamente)
        all_runs = list(p.findall(f'.//{wn("r")}'))
        for r in all_runs:
            rPr = r.find(wn('rPr'))
            if rPr is not None:
                # Rimuovi webHidden
                for wh in rPr.findall(wn('webHidden')):
                    rPr.remove(wh)
                # Fix font "0"
                for rf in rPr.findall(wn('rFonts')):
                    for attr in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
                        val = rf.get(wn(attr))
                        if val == '0':
                            rf.set(wn(attr), FONT_FIX)


def inject_toc_bookmarks(body, sdt_content):
    """Aggiunge i bookmark _Toc* mancanti ai paragrafi heading del documento
    per permettere ai campi PAGEREF del sommario di risolvere i numeri di pagina."""

    # 1. Estrai (bookmark_name, heading_text) dalle voci del sommario
    toc_refs = []
    for p in sdt_content.findall(wn('p')):
        for hl in p.findall(f'.//{wn("hyperlink")}'):
            anchor = hl.get(wn('anchor')) or hl.get('anchor', '')
            if not anchor.startswith('_Toc'):
                continue

            # Testo heading: tutti i <w:t> nei run PRIMA del campo PAGEREF (fldChar)
            texts = []
            for r in hl.findall(wn('r')):
                if r.find(wn('fldChar')) is not None:
                    break
                for t_elem in r.findall(wn('t')):
                    if t_elem.text:
                        texts.append(t_elem.text)

            heading_text = ''.join(texts).strip()
            if heading_text and anchor:
                toc_refs.append((anchor, heading_text))
            break  # un solo hyperlink per paragrafo

    if not toc_refs:
        print(f"    Bookmark injection: nessun riferimento _Toc trovato nel sommario")
        return 0

    # 2. Raccogli tutti i paragrafi del documento DOPO il sommario SDT
    all_paras = []
    past_sdt = False
    for elem in body:
        if elem.tag == wn('sdt'):
            past_sdt = True
            continue
        if past_sdt and elem.tag == wn('p'):
            text = get_para_text(elem).strip()
            if text:
                all_paras.append((elem, text))

    # 3. Per ogni voce TOC, trova il paragrafo corrispondente e inserisci bookmark
    matched = 0
    bookmark_id = 1000
    used_paras = set()

    for bm_name, toc_text in toc_refs:
        toc_norm = ' '.join(toc_text.lower().split())

        for i, (para_elem, para_text) in enumerate(all_paras):
            if i in used_paras:
                continue
            para_norm = ' '.join(para_text.lower().split())

            # Match flessibile: esatto, o uno inizia con l'altro
            if (para_norm == toc_norm or
                    para_norm.startswith(toc_norm) or
                    toc_norm.startswith(para_norm)):

                used_paras.add(i)

                bm_start = ET.Element(wn('bookmarkStart'))
                bm_start.set(wn('id'), str(bookmark_id))
                bm_start.set(wn('name'), bm_name)

                bm_end = ET.Element(wn('bookmarkEnd'))
                bm_end.set(wn('id'), str(bookmark_id))

                para_elem.insert(0, bm_start)
                para_elem.append(bm_end)

                bookmark_id += 1
                matched += 1
                break

    print(f"    Bookmark injection: {matched}/{len(toc_refs)} bookmark iniettati")
    return matched


# --- Modifica document.xml ---

def modify_document(tree, luogo, data, oggetto, committente):
    root = tree.getroot()
    body = root.find(f'.//{wn("body")}')
    if body is None:
        return None

    elements = list(body)

    # Trova "Sommario" e l'SDT del TOC
    sommario_idx = None
    sdt_idx = None
    for i, elem in enumerate(elements):
        if elem.tag == wn('p') and get_para_text(elem).strip().lower() == 'sommario':
            sommario_idx = i
        if elem.tag == wn('sdt') and sommario_idx is not None and sdt_idx is None:
            sdt_idx = i
            break

    if sommario_idx is None:
        # Fallback: cerca primo heading
        for i, elem in enumerate(elements):
            if elem.tag == wn('p'):
                style = get_para_style(elem)
                if style and 'eading' in style:
                    sommario_idx = i
                    break

    if sommario_idx is None:
        print("  ERRORE: non trovo il contenuto dopo la copertina")
        return None

    # 1. Rimuovi copertina (tutto prima di Sommario)
    for i in range(sommario_idx - 1, -1, -1):
        body.remove(elements[i])

    # 2. Filtra sommario: tieni solo livelli 1 e 2 + fix font/visibilita
    sdt_elem = None
    for elem in body:
        if elem.tag == wn('sdt'):
            sdt_elem = elem
            break

    if sdt_elem is not None:
        sdt_content = sdt_elem.find(wn('sdtContent'))
        if sdt_content is not None:
            to_remove = []
            for p in sdt_content.findall(wn('p')):
                style = get_para_style(p)
                text_val = get_para_text(p)
                if style and 'sommario' in style.lower():
                    if style not in ('Vocesommario1', 'Vocesommario2'):
                        to_remove.append(p)
                if text_val.strip().lower().startswith('copertina'):
                    to_remove.append(p)
            for p in to_remove:
                sdt_content.remove(p)

            # Fix font "0" e webHidden nelle voci rimaste
            fix_toc_formatting(sdt_content)

            # Inietta i bookmark _Toc* nei heading del documento
            inject_toc_bookmarks(body, sdt_content)

    # 3. Inserisci nuova prima pagina
    new_paras = build_first_page(luogo, data, oggetto, committente)
    for i, p in enumerate(new_paras):
        body.insert(i, p)

    return tree


# --- Modifica intestazioni ---

def update_header_text(header_xml_bytes, new_text):
    root = ET.fromstring(header_xml_bytes)
    for para in root.findall(f'.//{wn("p")}'):
        runs = para.findall(wn('r'))
        if not runs:
            continue
        first_rPr = runs[0].find(wn('rPr'))
        for run in runs:
            para.remove(run)
        new_run = ET.SubElement(para, wn('r'))
        if first_rPr is not None:
            new_run.append(deepcopy(first_rPr))
        new_t = ET.SubElement(new_run, wn('t'))
        new_t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        new_t.text = new_text
    return ET.tostring(root, encoding='unicode', xml_declaration=True)


# --- Modifica footer: solo numero pagina centrato ---

def make_page_number_footer(footer_xml_bytes):
    """Sostituisce il footer con solo il numero di pagina centrato."""
    root = ET.fromstring(footer_xml_bytes)
    # Rimuovi tutti i paragrafi esistenti
    for p in root.findall(wn('p')):
        root.remove(p)

    # Crea un paragrafo con solo il numero di pagina centrato
    p = ET.SubElement(root, wn('p'))
    pPr = ET.SubElement(p, wn('pPr'))
    ET.SubElement(pPr, wn('jc')).set(wn('val'), 'center')

    # Campo PAGE (begin)
    r1 = ET.SubElement(p, wn('r'))
    fc_begin = ET.SubElement(r1, wn('fldChar'))
    fc_begin.set(wn('fldCharType'), 'begin')

    # Campo PAGE (instrText)
    r2 = ET.SubElement(p, wn('r'))
    instr = ET.SubElement(r2, wn('instrText'))
    instr.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    instr.text = ' PAGE '

    # Campo PAGE (separate)
    r3 = ET.SubElement(p, wn('r'))
    fc_sep = ET.SubElement(r3, wn('fldChar'))
    fc_sep.set(wn('fldCharType'), 'separate')

    # Numero placeholder
    r4 = ET.SubElement(p, wn('r'))
    t = ET.SubElement(r4, wn('t'))
    t.text = '1'

    # Campo PAGE (end)
    r5 = ET.SubElement(p, wn('r'))
    fc_end = ET.SubElement(r5, wn('fldChar'))
    fc_end.set(wn('fldCharType'), 'end')

    return ET.tostring(root, encoding='unicode', xml_declaration=True)


# --- Processo completo DOCX ---

def process_docx(docx_path, output_path, luogo, data, oggetto, committente, intestazione):
    with tempfile.TemporaryDirectory() as tmpdir:
        with zipfile.ZipFile(docx_path, 'r') as zin:
            zin.extractall(tmpdir)
            namelist = zin.namelist()

        # 1. Modifica document.xml (copertina + sommario)
        doc_xml_path = os.path.join(tmpdir, 'word', 'document.xml')
        tree = ET.parse(doc_xml_path)
        result = modify_document(tree, luogo, data, oggetto, committente)
        if result is None:
            return False
        result.write(doc_xml_path, encoding='UTF-8', xml_declaration=True)

        # 2. Modifica intestazioni (header)
        for header_file in ['word/header1.xml', 'word/header2.xml']:
            hpath = os.path.join(tmpdir, header_file.replace('/', os.sep))
            if os.path.exists(hpath):
                with open(hpath, 'r', encoding='utf-8') as f:
                    content = f.read()
                new_content = update_header_text(content.encode('utf-8'), intestazione)
                with open(hpath, 'w', encoding='utf-8') as f:
                    f.write(new_content)

        # 3. Modifica footer: solo numero pagina
        for footer_file in ['word/footer1.xml', 'word/footer2.xml']:
            fpath = os.path.join(tmpdir, footer_file.replace('/', os.sep))
            if os.path.exists(fpath):
                with open(fpath, 'r', encoding='utf-8') as f:
                    content = f.read()
                new_content = make_page_number_footer(content.encode('utf-8'))
                with open(fpath, 'w', encoding='utf-8') as f:
                    f.write(new_content)

        # 4. Ricrea il DOCX
        with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for name in namelist:
                file_path = os.path.join(tmpdir, name.replace('/', os.sep))
                if os.path.exists(file_path) and os.path.isfile(file_path):
                    zout.write(file_path, name)

    return True


# --- Main interattivo ---

def main():
    config_path = sys.argv[1] if len(sys.argv) > 1 else 'config.json'
    if not os.path.exists(config_path):
        print(f"ERRORE: {config_path} non trovato")
        sys.exit(1)

    if not os.path.exists(SOFFICE):
        print(f"ERRORE: LibreOffice non trovato in: {SOFFICE}")
        sys.exit(1)

    config = load_config(config_path)
    script_dir = os.path.dirname(os.path.abspath(__file__))

    luogo = config['luogo']
    data = config['data']
    committente = config['committente']
    oggetto_fisso = config['oggetto_fisso']
    intestazione_prefisso = config['intestazione_prefisso']
    output_dir = os.path.join(script_dir, config.get('output_dir', 'output'))
    os.makedirs(output_dir, exist_ok=True)

    # Elenca file RTF disponibili
    rtf_files = sorted([f for f in os.listdir(script_dir) if f.lower().endswith('.rtf')])
    if not rtf_files:
        print("Nessun file RTF trovato nella cartella.")
        sys.exit(1)

    print()
    print("=== Convertitore Relazioni RTF -> DOCX/PDF ===")
    print()
    print("File RTF disponibili:")
    for i, f in enumerate(rtf_files, 1):
        print(f"  {i}. {f}")
    print(f"  0. Esci")
    print()

    while True:
        try:
            scelta = input("Scegli il numero del file (0 per uscire): ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\nUscita.")
            break

        if scelta == '0':
            print("Uscita.")
            break

        try:
            idx = int(scelta) - 1
            if idx < 0 or idx >= len(rtf_files):
                print("Numero non valido.")
                continue
        except ValueError:
            print("Inserisci un numero.")
            continue

        rtf_name = rtf_files[idx]
        rtf_path = os.path.join(script_dir, rtf_name)

        try:
            descrizione = input("Descrizione (es. Relazione di calcolo parte 1: corpo centrale): ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\nUscita.")
            break

        if not descrizione:
            print("Descrizione vuota, salto.")
            continue

        oggetto = f"{oggetto_fisso} {descrizione}"
        intestazione = f"{intestazione_prefisso} {descrizione}"
        base = os.path.splitext(rtf_name)[0]
        output_docx = os.path.join(output_dir, base + '.docx')
        output_pdf = os.path.join(output_dir, base + '.pdf')

        print()
        print(f"  File:        {rtf_name}")
        print(f"  Oggetto:     {oggetto}")
        print(f"  Intestaz.:   {intestazione}")
        print()

        # Step 1: RTF -> DOCX (LibreOffice)
        print("  [1/3] Conversione RTF -> DOCX...")
        with tempfile.TemporaryDirectory() as tmpdir:
            converted = convert_rtf_to_docx(rtf_path, tmpdir)
            if converted is None:
                print("  ERRORE nella conversione.")
                print()
                continue

            # Step 2: Modifica DOCX
            print("  [2/3] Modifica prima pagina, sommario, intestazioni, footer...")
            success = process_docx(converted, output_docx, luogo, data, oggetto, committente, intestazione)
            if not success:
                print("  ERRORE nella modifica DOCX.")
                print()
                continue

        # Step 3: DOCX -> PDF
        print("  [3/3] Generazione PDF...")
        pdf_result = convert_docx_to_pdf(output_docx, output_dir)

        print()
        print(f"  DOCX -> {output_docx}")
        if pdf_result:
            print(f"  PDF  -> {pdf_result}")
        else:
            print("  PDF  -> ERRORE")
        print()


if __name__ == '__main__':
    main()
