#!/usr/bin/env python3
"""
Zero-dependency Word (.docx) thesis proposal auditor.
Checks OOXML integrity, typography/spacing consistency, figure/table/equation numbering,
superscript citations, GB/T 7714 bibliography spacing, unit spacing, and common
Chinese engineering translationese / AI-style clichés.

Usage:
    python scripts/audit_docx.py <path/to/proposal.docx>
"""

import re
import sys
import zipfile
from collections import Counter
import xml.etree.ElementTree as ET
from xml.dom import minidom

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'm': 'http://schemas.openxmlformats.org/officeDocument/2006/math',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'v': 'urn:schemas-microsoft-com:vml',
}

# General engineering Chinese translationese, borrowed jargon & AI-style clichés
STYLE_PATTERNS = [
    ('翻译腔-被动语态', r'被提出|被采用|被测量为|被验证为|被广泛应用于'),
    ('翻译腔-英文直译', r'安装包络|活动包络|读出电路|性能退化|精度降级|利用已有.{0,12}信号'),
    ('黑话/生造拼凑词', r'复用|传感结构|测量单元|安装段|兼测|单组件|赋能|抓手|表征载体'),
    ('空壳动词高频', r'进行.{1,6}(?:分析|优化|补偿|验证|建模|求解|评估)|实现了对.{2,16}的'),
    ('典型AI模板腔', r'快速发展的背景下|发挥着至关重要的作用|举足轻重的作用|值得注意的是|不可否认的是|显而易见|毋庸置疑|有机结合|深度融合|强有力的(?:理论)?支撑|广阔的(?:工程)?应用前景'),
    ('易混口语/错词', r'做差|总共：|当前接线下的|共同漂移|差异漂移|由于.{2,15}的原因|为了.{2,15}的目的'),
    ('裸概念歧义风险', r'三维耦合仿真|双向耦合补偿'),
]


def p_full_text(p):
    return ''.join(
        el.text for el in p.iter()
        if el.tag in (f'{{{NS["w"]}}}t', f'{{{NS["m"]}}}t') and el.text
    )


def p_plain_text(p):
    return ''.join(t.text or '' for t in p.findall('.//w:t', NS))


def audit_docx(docx_path):
    print(f'=== AUDITING: {docx_path} ===')
    with zipfile.ZipFile(docx_path, 'r') as z:
        # 1. XML & .rels integrity
        xml_cnt = 0
        for name in z.namelist():
            if name.endswith('.xml') or name.endswith('.rels'):
                raw = z.read(name)
                ET.fromstring(raw)
                minidom.parseString(raw)
                xml_cnt += 1
        print(f'[PASS] XML/.rels integrity: {xml_cnt} files parsed cleanly (ElementTree + minidom).')

        doc_xml = z.read('word/document.xml')
        rels_xml = z.read('word/_rels/document.xml.rels')
        root = ET.fromstring(doc_xml)
        rels = {el.attrib['Id']: el.attrib['Target'] for el in ET.fromstring(rels_xml)}
        all_files = set(z.namelist())

    paras = root.findall('.//w:p', NS)
    sect_cnt = len(root.findall('.//w:sectPr', NS))
    blips = root.findall('.//a:blip', NS)
    vmls = root.findall('.//v:imagedata', NS)
    print(f'[INFO] Paragraphs: {len(paras)} | Sections: {sect_cnt} | DrawingML images: {len(blips)} | VML objects: {len(vmls)}')

    # 2. Image links & docPr uniqueness
    missing_media = []
    for b in blips:
        rid = b.attrib.get(f'{{{NS["r"]}}}embed', '')
        tgt = rels.get(rid, '')
        if not tgt or ('word/' + tgt.lstrip('/')) not in all_files:
            missing_media.append((rid, tgt))
    docpr_ids = [el.attrib.get('id') for el in root.findall('.//wp:docPr', NS)]
    dup_docpr = len(docpr_ids) - len(set(docpr_ids))
    if missing_media or dup_docpr:
        print(f'[WARN] Image issues: missing_media={missing_media}, duplicate_docPr={dup_docpr}')
    else:
        print(f'[PASS] All {len(blips)} embedded images valid; {len(docpr_ids)} unique wp:docPr IDs.')

    # 3. Figures, Tables, Equations continuity
    fig_caps = []
    fig_refs = set()
    tbl_caps = []
    for i, p in enumerate(paras):
        t = p_full_text(p).strip()
        m_cap = re.match(r'^图\s*(\d+)(.*)$', t)
        if m_cap and len(t) < 65:
            fig_caps.append((i, int(m_cap.group(1)), t, t.startswith(f'图{m_cap.group(1)}\u3000')))
        else:
            for num in re.findall(r'图\s*(\d+)', t):
                fig_refs.add(int(num))
        if re.match(r'^表\s*(\d+)', t) and len(t) < 65:
            tbl_caps.append((i, t))

    cap_nums = [c[1] for c in fig_caps]
    seq_ok = (cap_nums == list(range(1, len(cap_nums) + 1))) if cap_nums else True
    unreferenced = sorted(set(cap_nums) - fig_refs)
    orphan_refs = sorted(fig_refs - set(cap_nums))
    bad_space_caps = [(i, t) for i, _, t, fsp in fig_caps if not fsp]
    print(f'[INFO] Figure captions: {len(fig_caps)} (sequential={seq_ok}) | Table captions: {len(tbl_caps)}')
    if unreferenced:
        print(f'  [WARN] Unreferenced figure captions: {unreferenced}')
    if orphan_refs:
        print(f'  [WARN] Orphan in-text figure refs (no caption): {orphan_refs}')
    if bad_space_caps:
        print(f'  [WARN] Figure captions without full-width space (\\u3000): {bad_space_caps[:5]}')

    # 4. Citations & Bibliography
    bib_start = next((i for i, p in enumerate(paras) if p_plain_text(p).strip().startswith('参考文献')), None)
    body_end = bib_start if bib_start is not None else len(paras)
    non_sup = []
    sup_nums = set()
    for i in range(body_end):
        p = paras[i]
        t_all = p_plain_text(p).strip()
        for r in p.findall('.//w:r', NS):
            rt = ''.join(x.text or '' for x in r.findall('.//w:t', NS))
            for m in re.finditer(r'\[(\d+(?:[,，\-—–]\d+)*)\]', rt):
                va = r.find('.//w:vertAlign', NS)
                if va is not None and va.attrib.get(f'{{{NS["w"]}}}val') == 'superscript':
                    for part in re.split(r'[,，]', m.group(1)):
                        if re.search(r'[\-—–]', part):
                            a, b = [int(x) for x in re.split(r'[\-—–]', part)]
                            sup_nums.update(range(a, b + 1))
                        else:
                            sup_nums.add(int(part))
                else:
                    non_sup.append((i, m.group(0), t_all[:55]))
    print(f'[INFO] In-text superscript unique refs: {len(sup_nums)} | Non-superscript citations: {len(non_sup)}')
    for item in non_sup[:10]:
        print('  [WARN] Non-sup citation:', item)

    if bib_start is not None:
        bib_total = 0
        bib_no_space = []
        bib_has_sup = []
        for i in range(bib_start + 1, len(paras)):
            t = p_plain_text(paras[i]).strip()
            if re.match(r'^\[\d+\]', t):
                bib_total += 1
                if re.match(r'^\[\d+\]\S', t):
                    bib_no_space.append((i, t[:50]))
                if any(
                    r.find('.//w:vertAlign', NS) is not None and r.find('.//w:vertAlign', NS).attrib.get(f'{{{NS["w"]}}}val') == 'superscript'
                    for r in paras[i].findall('.//w:r', NS)
                ):
                    bib_has_sup.append((i, t[:50]))
        print(f'[INFO] Bibliography entries: {bib_total} | Missing space after [n]: {len(bib_no_space)} | Erroneous superscript: {len(bib_has_sup)}')

    # 5. Typography, Spacing, Invisible Chars & Unit Spacing
    ea_fonts = Counter()
    line_spacings = Counter()
    non_black = []
    invis_chars = []
    nospace_units = []
    mixed_punct = []

    for i in range(body_end):
        p = paras[i]
        t_plain = p_plain_text(p)
        if not t_plain.strip():
            continue
        if any(ch in t_plain for ch in ('\u00a0', '\u200b', '\ufeff')):
            invis_chars.append((i, repr(t_plain[:60])))
        for m in re.finditer(r'\d+(?:\.\d+)?(?:mm|μm|um|kHz|MHz|GHz|Hz|μH|mH|ppm|mA|mV|kW|MW|℃)', t_plain):
            nospace_units.append((i, m.group(0)))
        for m in re.finditer(r'[\u4e00-\u9fff][,.;:!?]', t_plain):
            mixed_punct.append((i, t_plain[max(0, m.start() - 6):m.end() + 8]))
        if len(t_plain.strip()) > 55:
            sp = p.find('w:pPr/w:spacing', NS)
            w_ns = NS['w']
            if sp is not None and sp.attrib.get(f'{{{w_ns}}}line'):
                ln_val = sp.attrib.get(f'{{{w_ns}}}line', '')
                lr_val = sp.attrib.get(f'{{{w_ns}}}lineRule', '')
                line_spacings[f'{ln_val}/{lr_val}'] += 1
        for r in p.findall('.//w:r', NS):
            rt = ''.join(x.text or '' for x in r.findall('.//w:t', NS))
            if not rt.strip():
                continue
            rPr = r.find('w:rPr', NS)
            if rPr is not None:
                rf = rPr.find('w:rFonts', NS)
                if rf is not None and rf.attrib.get(f'{{{NS["w"]}}}eastAsia'):
                    ea_fonts[rf.attrib[f'{{{NS["w"]}}}eastAsia']] += len(rt)
                col = rPr.find('w:color', NS)
                if col is not None:
                    cv = col.attrib.get(f'{{{NS["w"]}}}val', '').upper()
                    if cv not in ('000000', 'AUTO'):
                        non_black.append((i, cv, rt[:25]))

    print(f'[INFO] EastAsia fonts (chars): {dict(ea_fonts)}')
    print(f'[INFO] Prose line-spacing distribution: {dict(line_spacings)}')
    if non_black:
        print(f'  [WARN] Non-black text runs ({len(non_black)}): {non_black[:8]}')
    if invis_chars:
        print(f'  [WARN] NBSP/zero-width chars ({len(invis_chars)}): {invis_chars[:8]}')
    if nospace_units:
        print(f'  [WARN] Numbers attached to SI units without space ({len(nospace_units)}): {nospace_units[:12]}')
    if mixed_punct:
        print(f'  [WARN] English punctuation after Chinese char ({len(mixed_punct)}): {mixed_punct[:10]}')

    # 6. Literature Review character count (if section exists)
    lit_start = next((i for i, p in enumerate(paras) if '文献综述' in p_plain_text(p) and len(p_plain_text(p).strip()) < 25), None)
    if lit_start is not None and bib_start is not None and lit_start < bib_start:
        lit_txt = ''.join(p_full_text(p) for p in paras[lit_start + 1:bib_start])
        lit_chars = len(re.sub(r'\s+', '', lit_txt))
        print(f'[INFO] Literature Review non-whitespace chars: {lit_chars}')

    # 7. Language / Translationese / AI-cliché / Long-sentence scan
    print('\n=== LANGUAGE & STYLE AUDIT (Translationese / AI Clichés / Readability) ===')
    style_hits = 0
    long_clauses = []
    for i in range(body_end):
        t = p_full_text(paras[i]).strip()
        if len(t) < 20:
            continue
        for cat, pat in STYLE_PATTERNS:
            for m in re.finditer(pat, t):
                style_hits += 1
                frag = t[max(0, m.start() - 10):min(len(t), m.end() + 12)]
                print(f'  [STYLE/{cat}] P{i:04d}: ...{frag}...')
        # Flag ultra-long Chinese clauses without punctuation (>=34 Chinese chars)
        for clause in re.split(r'[，。；：！？、（）()【】]', t):
            c = clause.strip()
            cn_len = len(re.findall(r'[\u4e00-\u9fff]', c))
            if cn_len >= 34:
                long_clauses.append((i, cn_len, c))
    print(f'Total style/cliché hits: {style_hits}')
    if long_clauses:
        print(f'Ultra-long Chinese clauses without punctuation (>=34 CN chars, count={len(long_clauses)}):')
        for idx, ln, c in long_clauses[:10]:
            print(f'  [LONG {ln}ch] P{idx:04d}: {c}')


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print('Usage: python scripts/audit_docx.py <path/to/proposal.docx>')
        sys.exit(1)
    audit_docx(sys.argv[1])
