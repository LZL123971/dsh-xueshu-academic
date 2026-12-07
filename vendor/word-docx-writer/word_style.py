# -*- coding: utf-8 -*-
"""
Word 排版规范唯一来源（字体 / 字号 / 样式）

默认规范：
  中文 -> 宋体；西文 -> Times New Roman；默认黑色
  正文 (Normal)    -> 小四 12pt，首行缩进2字符、两端对齐、1.5倍行距、段前段后0
  标题 1          -> 三号 16pt（段前段后0、1.5倍行距、左对齐）
  标题 2          -> 四号 14pt
  标题 3          -> 小四 12pt
  图表题注         -> 小五 9pt 黑体不加粗居中

命令行：
  python word_style.py <file.docx> [--font 宋体] [--body 12] [--h1 22] [--h2 16] [--h3 12]
                       [--method auto|com|ooxml] [--no-runs]
"""
import os, re, sys, zipfile, shutil, tempfile

FONT = "宋体"                    # 中文（East Asian）字体
FONT_ASCII = "Times New Roman"   # 西文（Latin）字体
HEADING_FONT = "宋体"            # 标题字体（用户要求：标题仍用宋体）
CAPTION_FONT = "黑体"            # 图表题注字体（规范：小五号黑体不加粗）
CAPTION_SIZE = 9                 # 小五
COLOR = "000000"                 # 默认字体颜色：黑色（未特殊说明一律黑色）

# 中文字号 -> 磅值(pt)
CN_SIZE = {
    "初号": 42, "小初": 36, "一号": 26, "小一": 24, "二号": 22, "小二": 18,
    "三号": 16, "小三": 15, "四号": 14, "小四": 12, "五号": 10.5,
    "小五": 9, "六号": 7.5, "小六": 6.5, "七号": 5.5, "八号": 5,
}

# 默认字号规范（pt）：样式名 -> 磅值
DEFAULT_SPEC = {"正文": 12, "标题 1": 16, "标题 2": 14, "标题 3": 12}   # 小四/三号/四号/小四
BOLD_SPEC = {"正文": False, "标题 1": True, "标题 2": True, "标题 3": True}

# 样式解析提示（不同 Word 版本的 styleId / name 不同）
STYLE_HINTS = {
    "正文":   {"ids": {"a", "normal", "正文"}, "names": {"normal", "正文"}},
    "标题 1": {"ids": {"1", "heading1"}, "names": {"heading 1", "标题 1"}},
    "标题 2": {"ids": {"2", "heading2"}, "names": {"heading 2", "标题 2"}},
    "标题 3": {"ids": {"3", "heading3"}, "names": {"heading 3", "标题 3"}},
}
COM_BUILTIN = {"正文": -1, "标题 1": -2, "标题 2": -3, "标题 3": -4}  # wdStyleNormal / Heading1..3

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
def q(tag):
    return "{%s}%s" % (W, tag)

# --------------------------------------------------------------------------
# OOXML 实现（不依赖 Word）
# --------------------------------------------------------------------------
RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike',
             'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid',
             'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz',
             'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign',
             'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath']

def _register_ns(raw):
    import xml.etree.ElementTree as ET
    for p, u in re.findall(r'xmlns:([A-Za-z0-9_]+)="([^"]+)"', raw[:6000]):
        try:
            ET.register_namespace(p, u)
        except Exception:
            pass
    return ET

def _sort_rpr(rpr):
    kids = list(rpr)
    def key(el):
        t = el.tag.split('}')[-1]
        return RPR_ORDER.index(t) if t in RPR_ORDER else len(RPR_ORDER)
    for ch in sorted(kids, key=key):
        rpr.remove(ch); rpr.append(ch)

STYLE_ORDER = ['name', 'aliases', 'basedOn', 'next', 'link', 'autoRedefine', 'hidden',
               'uiPriority', 'semiHidden', 'unhideWhenUsed', 'qFormat', 'locked', 'personal',
               'personalCompose', 'personalReply', 'rsid', 'pPr', 'rPr', 'tblPr', 'trPr',
               'tcPr', 'tblStylePr']

def _sort_style(st):
    kids = list(st)
    def key(el):
        t = el.tag.split('}')[-1]
        return STYLE_ORDER.index(t) if t in STYLE_ORDER else len(STYLE_ORDER)
    for ch in sorted(kids, key=key):
        st.remove(ch); st.append(ch)

PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl',
             'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens',
             'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN',
             'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing',
             'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment',
             'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange']

def _sort_ppr(ppr):
    kids = list(ppr)
    def key(el):
        t = el.tag.split('}')[-1]
        return PPR_ORDER.index(t) if t in PPR_ORDER else len(PPR_ORDER)
    for ch in sorted(kids, key=key):
        ppr.remove(ch); ppr.append(ch)

def _get_or_add(parent, ET, tag):
    el = parent.find(q(tag))
    if el is None:
        el = ET.SubElement(parent, q(tag))
    return el

def _fill_ppr(ppr, ET, align=None, line=None, before=None, after=None,
              before_lines=None, after_lines=None, first_line_chars=None,
              first_line=None, left=None, hanging=None):
    need_sp = (line is not None) or (before is not None) or (after is not None) or (before_lines is not None) or (after_lines is not None)
    if need_sp:
        sp = _get_or_add(ppr, ET, 'spacing')
        if before is not None: sp.set(q('before'), str(before))
        if after is not None: sp.set(q('after'), str(after))
        if before_lines is not None: sp.set(q('beforeLines'), str(before_lines))
        if after_lines is not None: sp.set(q('afterLines'), str(after_lines))
        if line is not None:
            sp.set(q('line'), str(line))
            sp.set(q('lineRule'), 'auto')
    need_ind = (first_line_chars is not None) or (first_line is not None) or (left is not None)
    if need_ind:
        ind = _get_or_add(ppr, ET, 'ind')
        if first_line_chars is not None: ind.set(q('firstLineChars'), str(first_line_chars))
        if first_line is not None: ind.set(q('firstLine'), str(first_line))
        if left is not None: ind.set(q('left'), str(left))
        if hanging is not None: ind.set(q('hanging'), str(hanging))
    if align:
        jc = _get_or_add(ppr, ET, 'jc')
        jc.set(q('val'), align)
    _sort_ppr(ppr)
    return ppr

def _set_ppr(st, ET, **kw):
    ppr = st.find(q('pPr'))
    if ppr is None:
        ppr = ET.SubElement(st, q('pPr'))
    _fill_ppr(ppr, ET, **kw)
    _sort_style(st)
    return ppr

def _set_rpr(rpr, ET, font, size=None, bold=None, color=None, ascii_font=None):
    rf = rpr.find(q('rFonts'))
    if rf is None:
        rf = ET.Element(q('rFonts')); rpr.insert(0, rf)
    _asc = ascii_font if ascii_font is not None else FONT_ASCII
    rf.set(q('ascii'), _asc)
    rf.set(q('hAnsi'), _asc)
    rf.set(q('cs'), _asc)
    rf.set(q('eastAsia'), font)
    # 去掉主题字体属性，否则 Word 显示等线/主题字体而非宋体
    for a in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme', 'csTheme'):
        _k = q(a)
        if _k in rf.attrib:
            del rf.attrib[_k]
    if size is not None:
        for tag in ('sz', 'szCs'):
            el = rpr.find(q(tag))
            if el is None:
                el = ET.SubElement(rpr, q(tag))
            el.set(q('val'), str(int(round(float(size) * 2))))
    if bold is not None:
        b = rpr.find(q('b'))
        if bold:
            if b is None:
                b = ET.SubElement(rpr, q('b'))
            b.set(q('val'), '1')
        elif b is not None:
            rpr.remove(b)
    if color:
        el = rpr.find(q('color'))
        if el is None:
            el = ET.SubElement(rpr, q('color'))
        el.set(q('val'), color)
        for a in ('themeColor', 'themeTint', 'themeShade'):
            _k = q(a)
            if _k in el.attrib:
                del el.attrib[_k]
    _sort_rpr(rpr)
    return rpr

def _iter_styles(root, ET):
    for st in root.findall(q('style')):
        yield st

def enforce_ooxml(path, spec=None, font=FONT, all_font=True, runs=True, color=COLOR, run_fonts=False):
    """直接改写 docx 内的 styles.xml（及可选 document.xml 的 run 字体）。"""
    spec = spec or DEFAULT_SPEC
    z = zipfile.ZipFile(path)
    names = z.namelist()
    styles_raw = z.read('word/styles.xml').decode('utf-8')
    ET = _register_ns(styles_raw)
    root = ET.fromstring(styles_raw)
    # 1) docDefaults 默认字体/字号
    dd = root.find(q('docDefaults'))
    if dd is None:
        dd = ET.Element(q('docDefaults'))
        root.insert(0, dd)
    rprd = dd.find(q('rPrDefault'))
    if rprd is None:
        rprd = ET.SubElement(dd, q('rPrDefault'))
    rpr = rprd.find(q('rPr'))
    if rpr is None:
        rpr = ET.SubElement(rprd, q('rPr'))
    _set_rpr(rpr, ET, font, spec.get('正文'), color=color, ascii_font=FONT_ASCII)
    pprd = dd.find(q('pPrDefault'))
    if pprd is None:
        pprd = ET.SubElement(dd, q('pPrDefault'))
    dppr = pprd.find(q('pPr'))
    if dppr is None:
        dppr = ET.SubElement(pprd, q('pPr'))
    _fill_ppr(dppr, ET, align='both', line=360, before=0, after=0,
              first_line_chars=200, first_line=480)
    # 2) 逐样式设置字体（中文宋体 / 西文 Times New Roman）
    if all_font:
        for st in _iter_styles(root, ET):
            if st.get(q('type')) not in ('paragraph', 'character', 'table'):
                continue
            rp = st.find(q('rPr'))
            if rp is None:
                rp = ET.SubElement(st, q('rPr'))
            _set_rpr(rp, ET, font, None, None, color=color, ascii_font=FONT_ASCII)
            _sort_style(st)
    # 3) 指定样式设置字号/加粗
    for sname, size in spec.items():
        hints = STYLE_HINTS.get(sname, {"ids": set(), "names": set()})
        for st in _iter_styles(root, ET):
            sid = (st.get(q('styleId')) or '').lower()
            nm = st.find(q('name'))
            nmv = (nm.get(q('val')) if nm is not None else '') or ''
            if sid in hints['ids'] or nmv.lower() in hints['names']:
                rp = st.find(q('rPr'))
                if rp is None:
                    rp = ET.SubElement(st, q('rPr'))
                if sname.startswith('标题'):
                    _set_rpr(rp, ET, HEADING_FONT, size, BOLD_SPEC.get(sname),
                             color=color, ascii_font=HEADING_FONT)
                    _set_ppr(st, ET, align='left', line=360, before=0, after=0)
                else:
                    _set_rpr(rp, ET, FONT, size, BOLD_SPEC.get(sname),
                             color=color, ascii_font=FONT_ASCII)
                    _set_ppr(st, ET, align='both', line=360, before=0, after=0,
                             first_line_chars=200, first_line=480)
                break
    _decl = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + chr(13) + chr(10)
    new_styles_s = _decl + ET.tostring(root, encoding='unicode')
    _i = new_styles_s.find('<w:styles')
    _j = styles_raw.find('<w:styles')
    if _i >= 0 and _j >= 0:
        _ie = new_styles_s.find('>', _i) + 1
        _je = styles_raw.find('>', _j) + 1
        _new_root = new_styles_s[_i:_ie]
        _orig_root = styles_raw[_j:_je]
        for _m in re.finditer('xmlns:[A-Za-z0-9_]+="[^"]*"', _orig_root):
            _d = _m.group(0)
            _pre = _d.split(':')[1].split('=')[0]
            if ('xmlns:' + _pre + '=') not in _new_root:
                _new_root = _new_root[:-1] + ' ' + _d + '>'
        new_styles_s = new_styles_s[:_i] + _new_root + new_styles_s[_ie:]
    new_styles = new_styles_s.encode('utf-8')
    # 4) run 级字体统一（保证“全部字体宋体”）
    doc_raw = z.read('word/document.xml').decode('utf-8')
    if runs:
        if run_fonts:
            def repl(m):
                tag = m.group(0)
                tag = re.sub('w:ascii="[^"]*"', 'w:ascii="' + FONT_ASCII + '"', tag)
                tag = re.sub('w:hAnsi="[^"]*"', 'w:hAnsi="' + FONT_ASCII + '"', tag)
                tag = re.sub('w:cs="[^"]*"', 'w:cs="' + FONT_ASCII + '"', tag)
                tag = re.sub('w:eastAsia="[^"]*"', 'w:eastAsia="' + FONT + '"', tag)
                return tag
            doc_raw = re.sub('<w:rFonts[^>]*/>', repl, doc_raw)
        # run 级颜色统一：未特殊说明一律黑色
        if color:
            doc_raw = re.sub('<w:color[^>]*/>', '<w:color w:val="' + color + '"/>', doc_raw)
            doc_raw = re.sub('<w:color[^>]*>[^<]*</w:color>', '<w:color w:val="' + color + '"/>', doc_raw)
    # 5) 打开时自动更新域（目录）
    try:
        settings = z.read('word/settings.xml').decode('utf-8')
        if 'updateFields' not in settings:
            settings = re.sub(r'(<w:settings\b[^>]*>)', r'\1<w:updateFields w:val="true"/>',
                              settings, count=1)
    except KeyError:
        settings = None
    out = path + '.tmp'
    zo = zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED)
    for n in names:
        if n == 'word/styles.xml':
            zo.writestr(n, new_styles)
        elif n == 'word/document.xml':
            zo.writestr(n, doc_raw.encode('utf-8'))
        elif n == 'word/settings.xml' and settings is not None:
            zo.writestr(n, settings.encode('utf-8'))
        else:
            zo.writestr(n, z.read(n))
    zo.close(); z.close()
    import time
    for _ in range(8):
        try:
            os.replace(out, path); return True
        except PermissionError:
            time.sleep(0.4)
    import shutil as _sh
    _sh.copyfile(out, path)
    try: os.remove(out)
    except Exception: pass
    return True

# --------------------------------------------------------------------------
# Word COM 实现（Windows，最可靠）
# --------------------------------------------------------------------------
def _com_color(h):
    h = (h or '000000').lstrip('#')
    r = int(h[0:2], 16); g = int(h[2:4], 16); b = int(h[4:6], 16)
    return b * 65536 + g * 256 + r

def enforce_com(path, spec=None, font=FONT, update_toc=True, color=COLOR):
    spec = spec or DEFAULT_SPEC
    import win32com.client as wc
    path = os.path.abspath(path)
    word = wc.DispatchEx("Word.Application")
    word.Visible = False; word.DisplayAlerts = False
    try:
        doc = word.Documents.Open(path, ReadOnly=False, AddToRecentFiles=False)
        # 全部段落/字符样式字体统一
        for i in range(1, doc.Styles.Count + 1):
            st = doc.Styles(i)
            try:
                if st.Type in (1, 2):  # paragraph / character
                    st.Font.Name = FONT_ASCII
                    st.Font.NameFarEast = FONT
                    st.Font.NameAscii = FONT_ASCII
                    st.Font.NameOther = FONT
                    st.Font.Color = _com_color(color)
            except Exception:
                pass
        for sname, builtin in COM_BUILTIN.items():
            try:
                st = doc.Styles(builtin)
            except Exception:
                continue
            try:
                if sname.startswith('标题'):
                    st.Font.Name = HEADING_FONT; st.Font.NameFarEast = HEADING_FONT
                    st.Font.NameAscii = HEADING_FONT; st.Font.NameOther = HEADING_FONT
                    pf = st.ParagraphFormat
                    pf.Alignment = 0
                    pf.LineSpacingRule = 1
                    pf.SpaceBefore = 0; pf.SpaceAfter = 0
                    pf.FirstLineIndent = 0
                    pf.CharacterUnitFirstLineIndent = 0
                else:
                    st.Font.Name = FONT_ASCII; st.Font.NameFarEast = FONT
                    st.Font.NameAscii = FONT_ASCII; st.Font.NameOther = FONT
                    pf = st.ParagraphFormat
                    pf.Alignment = 3
                    pf.LineSpacingRule = 1
                    pf.SpaceBefore = 0; pf.SpaceAfter = 0
                    try:
                        pf.CharacterUnitFirstLineIndent = 2
                    except Exception:
                        pass
            except Exception:
                pass
            st.Font.Size = spec.get(sname, DEFAULT_SPEC[sname])
            st.Font.Bold = BOLD_SPEC.get(sname, False)
            st.Font.Color = _com_color(color)
        try:
            doc.Content.Font.Color = _com_color(color)
        except Exception:
            pass
        if update_toc:
            for i in range(1, doc.TablesOfContents.Count + 1):
                doc.TablesOfContents(i).Update()
            try:
                doc.Fields.Update()
            except Exception:
                pass
        doc.Save(); doc.Close(False)
        return True
    finally:
        word.Quit()

# ------------------------
# 统一入口
# --------------------------------------------------------------------------
def enforce(path, spec=None, font=FONT, method='auto', runs=True, update_toc=True, color=COLOR, run_fonts=False):
    if method in ('auto', 'com'):
        try:
            return enforce_com(path, spec, font, update_toc, color)
        except Exception as e:
            if method == 'com':
                raise
            sys.stderr.write('[word_style] COM 不可用（%s），改用 OOXML\n' % e)
    return enforce_ooxml(path, spec, font, runs=runs, color=color, run_fonts=run_fonts)

def parse_args(argv):
    path = None; opts = {}
    i = 0
    while i < len(argv):
        a = argv[i]
        if a.startswith('--'):
            k = a[2:]; v = argv[i + 1] if i + 1 < len(argv) else ''
            opts[k] = v; i += 2
        else:
            path = a; i += 1
    return path, opts

def main():
    path, o = parse_args(sys.argv[1:])
    if not path:
        print(__doc__); return 1
    spec = dict(DEFAULT_SPEC)
    if 'body' in o: spec['正文'] = float(o['body'])
    if 'h1' in o: spec['标题 1'] = float(o['h1'])
    if 'h2' in o: spec['标题 2'] = float(o['h2'])
    if 'h3' in o: spec['标题 3'] = float(o['h3'])
    font = o.get('font', FONT)
    color = o.get('color', COLOR)
    method = o.get('method', 'auto')
    runs = 'no-runs' not in o
    run_fonts = 'run-fonts' in o
    enforce(path, spec, font, method, runs, color=color, run_fonts=run_fonts)
    print('OK: %s  [font=%s color=%s body=%s h1=%s h2=%s h3=%s method=%s]'
          % (path, font, color, spec['正文'], spec['标题 1'], spec['标题 2'], spec['标题 3'], method))
    return 0

if __name__ == '__main__':
    sys.exit(main())

def resolve_ids(styles_or_path):
    """解析文档样式 id：返回 {'正文':id,'标题 1':id,'标题 2':id,'标题 3':id}。
    styles_or_path 可以是 .docx 路径，也可以是 styles.xml 的文本。"""
    import xml.etree.ElementTree as ET
    if os.path.exists(styles_or_path) and os.path.isfile(styles_or_path):
        z = zipfile.ZipFile(styles_or_path)
        raw = z.read('word/styles.xml').decode('utf-8'); z.close()
    else:
        raw = styles_or_path
    root = ET.fromstring(raw)
    out = {}
    for sname, hints in STYLE_HINTS.items():
        for st in root.findall(q('style')):
            sid = st.get(q('styleId')) or ''
            nm = st.find(q('name'))
            nmv = (nm.get(q('val')) if nm is not None else '') or ''
            if sid.lower() in hints['ids'] or nmv.lower() in hints['names']:
                out[sname] = sid
                break
    return out
