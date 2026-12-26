import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from docx import Document
from docx.oxml.ns import qn

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}

def emu_to_cm(val):
    if val is None:
        return None
    return round(int(val) / 360000, 2)

def twips_to_pt(val):
    if val is None:
        return None
    return round(int(val) / 20, 2)

def twips_to_cm(val):
    if val is None:
        return None
    return round(int(val) / 566.929, 2)

def halfpt_to_pt(val):
    if val is None:
        return None
    return round(int(val) / 2, 1)

def get_attr(el, attr):
    if el is None:
        return None
    return el.get(qn(attr))

def describe_borders(bdr_el):
    if bdr_el is None:
        return None
    res = {}
    for side in ['top', 'bottom', 'left', 'right', 'insideH', 'insideV', 'between']:
        s = bdr_el.find(qn(f'w:{side}'))
        if s is not None:
            res[side] = {k.split('}')[-1]: v for k, v in s.attrib.items()}
    return res or None

def describe_shd(shd_el):
    if shd_el is None:
        return None
    return {k.split('}')[-1]: v for k, v in shd_el.attrib.items()}

def describe_rpr(rpr):
    if rpr is None:
        return {}
    info = {}
    rStyle = rpr.find(qn('w:rStyle'))
    if rStyle is not None:
        info['rStyle'] = get_attr(rStyle, 'w:val')
    rFonts = rpr.find(qn('w:rFonts'))
    if rFonts is not None:
        fonts = {k.split('}')[-1]: v for k, v in rFonts.attrib.items()}
        info['fonts'] = fonts
    sz = rpr.find(qn('w:sz'))
    if sz is not None:
        info['sz_pt'] = halfpt_to_pt(get_attr(sz, 'w:val'))
    color = rpr.find(qn('w:color'))
    if color is not None:
        info['color'] = get_attr(color, 'w:val')
    for flag in ['b', 'i', 'u', 'strike', 'caps', 'smallCaps']:
        el = rpr.find(qn(f'w:{flag}'))
        if el is not None:
            val = get_attr(el, 'w:val')
            info[flag] = True if val is None else val
    shd = rpr.find(qn('w:shd'))
    if shd is not None:
        info['shd'] = describe_shd(shd)
    hl = rpr.find(qn('w:highlight'))
    if hl is not None:
        info['highlight'] = get_attr(hl, 'w:val')
    va = rpr.find(qn('w:vertAlign'))
    if va is not None:
        info['vertAlign'] = get_attr(va, 'w:val')
    return info

def describe_ppr(ppr):
    if ppr is None:
        return {}
    info = {}
    pStyle = ppr.find(qn('w:pStyle'))
    if pStyle is not None:
        info['style'] = get_attr(pStyle, 'w:val')
    jc = ppr.find(qn('w:jc'))
    if jc is not None:
        info['align'] = get_attr(jc, 'w:val')
    spacing = ppr.find(qn('w:spacing'))
    if spacing is not None:
        sp = {}
        for k in ['before', 'after', 'line', 'lineRule', 'beforeAutoSpacing', 'afterAutoSpacing']:
            v = get_attr(spacing, f'w:{k}')
            if v is not None:
                if k in ('before', 'after'):
                    sp[k + '_pt'] = twips_to_pt(v)
                elif k == 'line':
                    sp['line_raw'] = int(v)
                    sp['line_mult_or_pt'] = round(int(v)/240, 2)
                else:
                    sp[k] = v
        info['spacing'] = sp
    ind = ppr.find(qn('w:ind'))
    if ind is not None:
        ind_d = {}
        for k, v in ind.attrib.items():
            kn = k.split('}')[-1]
            try:
                ind_d[kn + '_pt'] = twips_to_pt(v)
            except Exception:
                ind_d[kn] = v
        info['ind'] = ind_d
    numPr = ppr.find(qn('w:numPr'))
    if numPr is not None:
        ilvl = numPr.find(qn('w:ilvl'))
        numId = numPr.find(qn('w:numId'))
        info['numPr'] = {
            'numId': get_attr(numId, 'w:val'),
            'ilvl': get_attr(ilvl, 'w:val'),
        }
    pBdr = ppr.find(qn('w:pBdr'))
    if pBdr is not None:
        info['pBdr'] = describe_borders(pBdr)
    shd = ppr.find(qn('w:shd'))
    if shd is not None:
        info['shd'] = describe_shd(shd)
    for flag in ['keepNext', 'keepLines', 'pageBreakBefore', 'widowControl']:
        el = ppr.find(qn(f'w:{flag}'))
        if el is not None:
            val = get_attr(el, 'w:val')
            info[flag] = True if val is None else val
    tabs = ppr.find(qn('w:tabs'))
    if tabs is not None:
        info['tabs'] = [{k.split('}')[-1]: v for k, v in t.attrib.items()} for t in tabs.findall(qn('w:tab'))]
    rpr = ppr.find(qn('w:rPr'))
    if rpr is not None:
        rinfo = describe_rpr(rpr)
        if rinfo:
            info['para_rPr'] = rinfo
    return info

def extract_paragraph(p_el, rels_map=None):
    ppr = describe_ppr(p_el.find(qn('w:pPr')))
    runs = []
    full_text = []
    for child in p_el:
        tag = child.tag.split('}')[-1]
        if tag == 'r':
            rpr = describe_rpr(child.find(qn('w:rPr')))
            pieces = []
            extras = []
            for sub in child:
                stag = sub.tag.split('}')[-1]
                if stag == 't':
                    pieces.append(sub.text or '')
                elif stag == 'tab':
                    pieces.append('\\t')
                elif stag == 'br':
                    btype = get_attr(sub, 'w:type')
                    pieces.append(f'\\n[{btype or "line"}]')
                elif stag == 'cr':
                    pieces.append('\\n[cr]')
                elif stag == 'instrText':
                    extras.append(f'FIELD:{sub.text}')
                elif stag == 'drawing':
                    # inspect image size and rId
                    extent = sub.find('.//' + qn('wp:extent'))
                    blip = sub.find('.//' + qn('a:blip'))
                    docPr = sub.find('.//' + qn('wp:docPr'))
                    cx = extent.get('cx') if extent is not None else None
                    cy = extent.get('cy') if extent is not None else None
                    rid = blip.get(qn('r:embed')) if blip is not None else None
                    target = rels_map.get(rid) if (rels_map and rid) else rid
                    name = docPr.get('name') if docPr is not None else None
                    descr = docPr.get('descr') if docPr is not None else None
                    extras.append(f'IMAGE(name={name}, target={target}, w={emu_to_cm(cx)}cm, h={emu_to_cm(cy)}cm, descr={descr})')
            txt = ''.join(pieces)
            full_text.append(txt)
            if txt or extras or rpr:
                runs.append({'text': txt, 'rPr': rpr, 'extras': extras})
        elif tag == 'hyperlink':
            htxt = ''.join(t.text or '' for t in child.findall('.//' + qn('w:t')))
            full_text.append(f'[LINK:{htxt}]')
            runs.append({'text': f'[LINK:{htxt}]', 'rPr': {}, 'extras': [dict(child.attrib)]})
        elif tag == 'fldSimple':
            instr = get_attr(child, 'w:instr')
            ftxt = ''.join(t.text or '' for t in child.findall('.//' + qn('w:t')))
            full_text.append(f'[FLD:{instr}={ftxt}]')
            runs.append({'text': f'[FLD:{instr}={ftxt}]', 'rPr': {}, 'extras': []})
    return {
        'text': ''.join(full_text),
        'pPr': ppr,
        'runs': runs,
    }

def extract_table(tbl_el, rels_map=None):
    tblPr = tbl_el.find(qn('w:tblPr'))
    tinfo = {}
    if tblPr is not None:
        ts = tblPr.find(qn('w:tblStyle'))
        if ts is not None:
            tinfo['style'] = get_attr(ts, 'w:val')
        tw = tblPr.find(qn('w:tblW'))
        if tw is not None:
            tinfo['tblW'] = {k.split('}')[-1]: v for k, v in tw.attrib.items()}
        jc = tblPr.find(qn('w:jc'))
        if jc is not None:
            tinfo['align'] = get_attr(jc, 'w:val')
        tblInd = tblPr.find(qn('w:tblInd'))
        if tblInd is not None:
            tinfo['tblInd'] = {k.split('}')[-1]: v for k, v in tblInd.attrib.items()}
        tblBorders = tblPr.find(qn('w:tblBorders'))
        if tblBorders is not None:
            tinfo['borders'] = describe_borders(tblBorders)
        tblCellMar = tblPr.find(qn('w:tblCellMar'))
        if tblCellMar is not None:
            cm = {}
            for side in ['top', 'bottom', 'left', 'right']:
                s = tblCellMar.find(qn(f'w:{side}'))
                if s is not None:
                    cm[side] = {k.split('}')[-1]: v for k, v in s.attrib.items()}
            tinfo['cellMar'] = cm
        tblLayout = tblPr.find(qn('w:tblLayout'))
        if tblLayout is not None:
            tinfo['layout'] = get_attr(tblLayout, 'w:type')
        shd = tblPr.find(qn('w:shd'))
        if shd is not None:
            tinfo['shd'] = describe_shd(shd)
    tblGrid = tbl_el.find(qn('w:tblGrid'))
    if tblGrid is not None:
        tinfo['gridCols_cm'] = [twips_to_cm(get_attr(gc, 'w:w')) for gc in tblGrid.findall(qn('w:gridCol'))]
        tinfo['gridCols_twips'] = [get_attr(gc, 'w:w') for gc in tblGrid.findall(qn('w:gridCol'))]

    rows = []
    for tr in tbl_el.findall(qn('w:tr')):
        trPr = tr.find(qn('w:trPr'))
        rinfo = {}
        if trPr is not None:
            if trPr.find(qn('w:tblHeader')) is not None:
                rinfo['tblHeader'] = True
            if trPr.find(qn('w:cantSplit')) is not None:
                rinfo['cantSplit'] = True
            trH = trPr.find(qn('w:trHeight'))
            if trH is not None:
                rinfo['trHeight'] = {k.split('}')[-1]: v for k, v in trH.attrib.items()}
        cells = []
        for tc in tr.findall(qn('w:tc')):
            tcPr = tc.find(qn('w:tcPr'))
            cinfo = {}
            if tcPr is not None:
                tcW = tcPr.find(qn('w:tcW'))
                if tcW is not None:
                    cinfo['w'] = {k.split('}')[-1]: v for k, v in tcW.attrib.items()}
                gs = tcPr.find(qn('w:gridSpan'))
                if gs is not None:
                    cinfo['gridSpan'] = get_attr(gs, 'w:val')
                vm = tcPr.find(qn('w:vMerge'))
                if vm is not None:
                    cinfo['vMerge'] = get_attr(vm, 'w:val') or 'continue'
                shd = tcPr.find(qn('w:shd'))
                if shd is not None:
                    cinfo['shd'] = describe_shd(shd)
                va = tcPr.find(qn('w:vAlign'))
                if va is not None:
                    cinfo['vAlign'] = get_attr(va, 'w:val')
                tcBdr = tcPr.find(qn('w:tcBorders'))
                if tcBdr is not None:
                    cinfo['borders'] = describe_borders(tcBdr)
                tcMar = tcPr.find(qn('w:tcMar'))
                if tcMar is not None:
                    cm = {}
                    for side in ['top', 'bottom', 'left', 'right']:
                        s = tcMar.find(qn(f'w:{side}'))
                        if s is not None:
                            cm[side] = {k.split('}')[-1]: v for k, v in s.attrib.items()}
                    cinfo['tcMar'] = cm
            cparas = []
            for p in tc.findall(qn('w:p')):
                cparas.append(extract_paragraph(p, rels_map))
            cells.append({'tcPr': cinfo, 'paras': cparas})
        rows.append({'trPr': rinfo, 'cells': cells})
    return {'tblPr': tinfo, 'rows': rows}

def inspect_docx(path, out_path):
    doc = Document(path)
    lines = []
    def log(s=''):
        lines.append(str(s))

    log('=' * 90)
    log(f'FILE: {path}')
    log('=' * 90)

    # Zip contents & media
    with zipfile.ZipFile(path, 'r') as zf:
        names = zf.namelist()
        log('\n--- ZIP STRUCTURE ---')
        for n in names:
            info = zf.getinfo(n)
            log(f'  {n} ({info.file_size} bytes)')

        # Core properties
        if 'docProps/core.xml' in names:
            log('\n--- CORE PROPS ---')
            log(zf.read('docProps/core.xml').decode('utf-8', errors='replace'))

        # Theme colors & fonts
        if 'word/theme/theme1.xml' in names:
            log('\n--- THEME (Fonts & Colors) ---')
            troot = ET.fromstring(zf.read('word/theme/theme1.xml'))
            for tag_name in ['clrScheme', 'fontScheme']:
                el = troot.find('.//' + qn(f'a:{tag_name}'))
                if el is not None:
                    log(ET.tostring(el, encoding='unicode'))

        # Document rels
        rels_map = {}
        if 'word/_rels/document.xml.rels' in names:
            rroot = ET.fromstring(zf.read('word/_rels/document.xml.rels'))
            for rel in rroot:
                rels_map[rel.get('Id')] = rel.get('Target')

        # Styles summary
        if 'word/styles.xml' in names:
            log('\n--- STYLES.XML (Defaults & Defined Styles) ---')
            sroot = ET.fromstring(zf.read('word/styles.xml'))
            dd = sroot.find(qn('w:docDefaults'))
            if dd is not None:
                rdef = dd.find('.//' + qn('w:rPr'))
                pdef = dd.find('.//' + qn('w:pPr'))
                log(f'  docDefaults rPr: {describe_rpr(rdef)}')
                log(f'  docDefaults pPr: {describe_ppr(pdef)}')
            for st in sroot.findall(qn('w:style')):
                sid = get_attr(st, 'w:styleId')
                stype = get_attr(st, 'w:type')
                name_el = st.find(qn('w:name'))
                sname = get_attr(name_el, 'w:val') if name_el is not None else ''
                based = st.find(qn('w:basedOn'))
                based_val = get_attr(based, 'w:val') if based is not None else None
                ppr = describe_ppr(st.find(qn('w:pPr')))
                rpr = describe_rpr(st.find(qn('w:rPr')))
                # Log important styles
                if sid in ('Normal', 'Heading1', 'Heading2', 'Heading3', 'Heading4', 'Title', 'Subtitle', 'ListParagraph', 'Header', 'Footer', 'Caption', 'Quote', 'IntenseQuote') or 'Heading' in sname or 'Table' in sname or stype == 'paragraph':
                    log(f'  Style [{stype}] id={sid} name="{sname}" basedOn={based_val}')
                    if ppr:
                        log(f'    pPr: {ppr}')
                    if rpr:
                        log(f'    rPr: {rpr}')

        # Numbering summary
        if 'word/numbering.xml' in names:
            log('\n--- NUMBERING.XML ---')
            nroot = ET.fromstring(zf.read('word/numbering.xml'))
            for an in nroot.findall(qn('w:abstractNum')):
                aid = get_attr(an, 'w:abstractNumId')
                lvls = []
                for lv in an.findall(qn('w:lvl')):
                    ilvl = get_attr(lv, 'w:ilvl')
                    fmt = get_attr(lv.find(qn('w:numFmt')), 'w:val')
                    lvlText = get_attr(lv.find(qn('w:lvlText')), 'w:val')
                    ppr = describe_ppr(lv.find(qn('w:pPr')))
                    rpr = describe_rpr(lv.find(qn('w:rPr')))
                    lvls.append(f'L{ilvl}(fmt={fmt}, txt={lvlText!r}, ind={ppr.get("ind")}, font={rpr.get("fonts")})')
                log(f'  abstractNum {aid}: ' + ' | '.join(lvls[:4]))
            for nm in nroot.findall(qn('w:num')):
                nid = get_attr(nm, 'w:numId')
                aid_el = nm.find(qn('w:abstractNumId'))
                log(f'  numId {nid} -> abstractNumId {get_attr(aid_el, "w:val")}')

    # Sections, Page Setup, Headers, Footers
    log('\n--- SECTIONS / PAGE SETUP / HEADERS / FOOTERS ---')
    for i, sec in enumerate(doc.sections):
        log(f'Section {i}:')
        log(f'  page: {round(sec.page_width.cm, 2)}cm x {round(sec.page_height.cm, 2)}cm, orientation={sec.orientation}')
        log(f'  margins (cm): top={round(sec.top_margin.cm, 2)}, bottom={round(sec.bottom_margin.cm, 2)}, left={round(sec.left_margin.cm, 2)}, right={round(sec.right_margin.cm, 2)}')
        log(f'  header_dist={round(sec.header_distance.cm, 2)}cm, footer_dist={round(sec.footer_distance.cm, 2)}cm, diff_first_page={sec.different_first_page_header_footer}')
        for hf_name, hf in [
            ('header', sec.header),
            ('first_page_header', sec.first_page_header),
            ('footer', sec.footer),
            ('first_page_footer', sec.first_page_footer),
        ]:
            if not hf.is_linked_to_previous or i == 0:
                hf_el = hf._element
                has_content = False
                hf_lines = []
                for child in hf_el:
                    ctag = child.tag.split('}')[-1]
                    if ctag == 'p':
                        pd = extract_paragraph(child)
                        if pd['text'] or pd['pPr'] or pd['runs']:
                            has_content = True
                            hf_lines.append(f'    P: {pd["text"]!r} | pPr={pd["pPr"]} | runs={pd["runs"]}')
                    elif ctag == 'tbl':
                        has_content = True
                        td = extract_table(child)
                        hf_lines.append(f'    TBL: {td}')
                if has_content:
                    log(f'  [{hf_name}]:')
                    lines.extend(hf_lines)

    # Body elements in exact order
    log('\n--- BODY CONTENT (EXACT ORDER) ---')
    body = doc.element.body
    p_idx = 0
    t_idx = 0
    for child in body:
        tag = child.tag.split('}')[-1]
        if tag == 'p':
            p_idx += 1
            pd = extract_paragraph(child, rels_map)
            log(f'\n[P#{p_idx}] TEXT: {pd["text"]!r}')
            if pd['pPr']:
                log(f'  pPr: {pd["pPr"]}')
            for ri, r in enumerate(pd['runs']):
                log(f'  R{ri}: {r["text"]!r} | rPr={r["rPr"]}' + (f' | extras={r["extras"]}' if r['extras'] else ''))
        elif tag == 'tbl':
            t_idx += 1
            td = extract_table(child, rels_map)
            log(f'\n[TBL#{t_idx}] tblPr: {td["tblPr"]}')
            log(f'  Dimensions: {len(td["rows"])} rows')
            for ri, row in enumerate(td['rows']):
                log(f'  Row {ri} (trPr={row["trPr"]}):')
                for ci, cell in enumerate(row['cells']):
                    log(f'    Cell ({ri},{ci}) tcPr={cell["tcPr"]}:')
                    for pi, cp in enumerate(cell['paras']):
                        log(f'      p{pi}: {cp["text"]!r} | pPr={cp["pPr"]}')
                        for rri, r in enumerate(cp['runs']):
                            if r['rPr'] or r['extras'] or len(cp['runs']) > 1:
                                log(f'        r{rri}: {r["text"]!r} | rPr={r["rPr"]}' + (f' | extras={r["extras"]}' if r['extras'] else ''))
        elif tag == 'sectPr':
            pgBorders = child.find(qn('w:pgBorders'))
            if pgBorders is not None:
                log(f'\n[SECTPR] pgBorders: {describe_borders(pgBorders)}')

    with open(out_path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))
    print(f'Wrote {len(lines)} lines to {out_path}')

def parse_args(argv=None):
    import argparse
    parser = argparse.ArgumentParser(description='Soi cấu trúc XML, lề, font, style và bảng của tệp .docx mẫu.')
    parser.add_argument('docx_path', nargs='?', default=None, help='Đường dẫn tệp .docx cần phân tích.')
    parser.add_argument('--docx', '--target', dest='docx_opt', default=None, help='Alias tùy chọn cho đường dẫn tệp .docx cần phân tích.')
    parser.add_argument('--out', default=None, help='Đường dẫn tệp .txt lưu báo cáo (mặc định: <tên>_inspect.txt cùng thư mục).')
    args = parser.parse_args(argv)
    chosen = args.docx_path or args.docx_opt
    if not chosen:
        parser.error('Vui lòng truyền đường dẫn tệp .docx (đối số vị trí hoặc --docx / --target).')
    args.docx_path = chosen
    return args


if __name__ == '__main__':
    args = parse_args()
    in_path = os.path.abspath(args.docx_path)
    out_txt = args.out or f"{os.path.splitext(in_path)[0]}_inspect.txt"
    inspect_docx(in_path, out_txt)
