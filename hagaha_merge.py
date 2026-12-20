# -*- coding: utf-8 -*-
"""
שילוב הגהה בקובץ ערוך  —  hagaha_merge.py
=========================================

מה הסקריפט עושה
---------------
מקבל שני קובצי Word:
  1. הקובץ הערוך ("מודל") – הקובץ שעבר עריכה. מותר שיהיו בו שינויים במעקב של העורך.
  2. הקובץ המוגה – אותו תוכן, אחרי שמגיה בדק אותו מול כתב היד (עם הערות סקירה של המגיה).

ויוצר קובץ חדש: עותק של הקובץ הערוך, ובו תיקוני ההגהה – הכל במעקב אחר שינויים
(תחת שם הכותב "הגהה"), כך שאפשר לקבל או לדחות כל תיקון בנפרד:
  * מילה שבהגהה כתובה אחרת מבקובץ הערוך – המילה שבקובץ הערוך נמחקת ונכתבת מילת ההגהה.
  * תיקון עורך בסגנון  ($מילה שגויה) [$מילה נכונה]  שהמגיה כבר תיקן בהגהה –
    הצירוף כולו מוחלף במילה הנכונה בלבד.
  * מילים בודדות (עד 3) שנוספו או חסרות בהגהה – נוספות / נמחקות.
  * קטע קצר שמופיע רק בהגהה ומסומן בהערה "ליתא בוורד" – נוסף.
  * קטע שהמגיה העביר למקום אחר (לפי כתב היד) – נשאר במקומו, ונוספת עליו הערת סקירה
    שמציינת לאן הועבר. התיקונים לקטע נלקחים מהעותק שבמקום החדש (זה שנבדק מול כת"י).
  * הערות הסקירה של המגיה מועתקות לקובץ החדש, כל אחת למקום המתאים.

הבדלים שנובעים מעבודת העורך עצמה לא משתנים: פיסוק, קודים (<דה> {מז} וכו'),
פתיחת ראשי תיבות, כתיב מלא/חסר, אלקים/אלהים, מראי מקומות.

הקובץ הערוך המקורי לא משתנה. בנוסף נוצר דוח (קובץ CSV שנפתח באקסל) עם רשימת כל השינויים.

דרישות
------
* Python 3.8 ומעלה  (https://www.python.org – בהתקנה לסמן "Add Python to PATH")
* החבילה lxml. אם היא חסרה, הסקריפט יציע להתקין אותה אוטומטית
  (או ידנית:  py -m pip install lxml)

שני הקבצים חייבים להיות בפורמט ‎.docx. קובץ ‎.rtf או ‎.doc – לפתוח ב-Word ולשמור בשם כ"מסמך Word (‎*.docx)".

הפעלה
-----
* בלחיצה כפולה על הקובץ (או על run_hagaha.bat) – ייפתחו חלונות לבחירת הקבצים.
* משורת הפקודה:
      py hagaha_merge.py "קובץ ערוך.docx" "קובץ מוגה.docx"
  אפשרויות:
      -o "פלט.docx"        שם קובץ הפלט (ברירת מחדל: "<שם הקובץ הערוך> - עם הגהה.docx")
      --author "שם"        שם הכותב של השינויים במעקב (ברירת מחדל: הגהה)

ההשוואה עצמה לוקחת כמה דקות בקובץ ארוך – זה תקין.
"""

import sys, os, re, io, copy, bisect, csv, zipfile, datetime, argparse
from difflib import SequenceMatcher
from collections import defaultdict

GUI = False

# ----------------------------------------------------------------------------- utilities
def say(msg):
    try:
        print(msg, flush=True)
    except UnicodeEncodeError:
        sys.stdout.buffer.write((msg + '\n').encode('utf-8')); sys.stdout.flush()

def fail(msg):
    say('\nשגיאה: ' + msg)
    if GUI:
        try:
            import tkinter as tk
            from tkinter import messagebox
            r_ = tk.Tk(); r_.withdraw(); r_.attributes('-topmost', True)
            messagebox.showerror('שילוב הגהה', msg, parent=r_); r_.destroy()
        except Exception:
            pass
    sys.exit(1)

def ensure_lxml():
    try:
        import lxml  # noqa
        return
    except ImportError:
        pass
    q_ = 'החבילה lxml לא מותקנת, והסקריפט צריך אותה. להתקין אותה עכשיו? (דרוש חיבור לאינטרנט)'
    ok = False
    if GUI:
        try:
            import tkinter as tk
            from tkinter import messagebox
            r_ = tk.Tk(); r_.withdraw(); r_.attributes('-topmost', True)
            ok = messagebox.askyesno('שילוב הגהה', q_, parent=r_); r_.destroy()
        except Exception:
            ok = False
    else:
        say(q_ + ' [y/n] ')
        ok = input().strip().lower() in ('y', 'yes', 'כ', 'כן')
    if not ok:
        fail('יש להתקין את lxml:  py -m pip install lxml')
    import subprocess
    r = subprocess.run([sys.executable, '-m', 'pip', 'install', 'lxml'])
    if r.returncode != 0:
        fail('ההתקנה נכשלה. נסה ידנית:  py -m pip install lxml')
    import importlib; importlib.invalidate_caches()


# ----------------------------------------------------------------------------- docx model
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
def q(t): return '{%s}%s' % (W, t)
PM = '¶'          # paragraph mark in the text streams
FN = ''          # footnote reference placeholder
XMLSPACE = '{http://www.w3.org/XML/1998/namespace}space'
CONTAINERS = ('hyperlink', 'smartTag', 'fldSimple', 'customXml', 'sdt', 'sdtContent')


def local(el):
    from lxml import etree
    return etree.QName(el).localname if isinstance(el.tag, str) else ''


def run_chars(r):
    for ch in r:
        tag = local(ch)
        if tag in ('t', 'delText'):
            for c in (ch.text or ''):
                yield c
        elif tag == 'tab':
            yield '\t'
        elif tag == 'footnoteReference':
            yield FN


def top_paragraphs(body):
    """paragraphs of the body (incl. tables), but not paragraphs nested inside another paragraph (text boxes)."""
    for p in body.iter(q('p')):
        a = p.getparent(); nested = False
        while a is not None:
            if a.tag == q('p'): nested = True; break
            a = a.getparent()
        if not nested:
            yield p


class Model:
    """The edited file. B = base text (editor's tracked changes rejected), V = visible text (accepted)."""
    def __init__(self, root):
        self.root = root
        body = root.find(q('body'))
        self.runs = []; self.B = []; self.Bv = []; self.V = []; self.Vsrc = []; self.Vb = []
        for p in top_paragraphs(body):
            self._walk(p, 'N', None)
            ppr = p.find(q('pPr')); rp = ppr.find(q('rPr')) if ppr is not None else None
            mark = 'N'
            if rp is not None and rp.find(q('del')) is not None: mark = 'D'
            if rp is not None and rp.find(q('ins')) is not None: mark = 'I'
            if mark != 'I':
                self.B.append(PM); self.Bv.append(len(self.V) if mark == 'N' else None)
            if mark != 'D':
                self.V.append(PM); self.Vsrc.append(None); self.Vb.append(len(self.B) - 1 if mark == 'N' else None)
        self.B = ''.join(self.B); self.Vs = ''.join(self.V)

    def _walk(self, el, mode, wrapper):
        for ch in el:
            tag = local(ch)
            if tag == 'pPr': continue
            if tag == 'ins': self._walk(ch, 'I', ch)
            elif tag == 'del': self._walk(ch, 'D', ch)
            elif tag in CONTAINERS: self._walk(ch, mode, wrapper)
            elif tag == 'r':
                ri = len(self.runs)
                info = {'el': ch, 'mode': mode, 'wrapper': wrapper, 'chars': [], 'v': [],
                        'special': any(ch.find(q(t)) is not None for t in
                                       ('footnoteReference', 'endnoteReference', 'commentReference', 'fldChar', 'instrText', 'drawing', 'pict', 'object'))}
                for off, c in enumerate(run_chars(ch)):
                    info['chars'].append(c)
                    bi = vi = None
                    if mode in ('N', 'D'):
                        bi = len(self.B); self.B.append(c)
                    if mode in ('N', 'I'):
                        vi = len(self.V); self.V.append(c); self.Vsrc.append((ri, off)); self.Vb.append(bi)
                    if bi is not None: self.Bv.append(vi)
                    info['v'].append(vi)
                self.runs.append(info)

    def ok_v(self, v):
        src = self.Vsrc[v] if 0 <= v < len(self.Vsrc) else None
        return src is not None and not self.runs[src[0]]['special'] and self.runs[src[0]]['mode'] != 'D'

    def plain_v(self, v):
        return self.ok_v(v) and self.runs[self.Vsrc[v][0]]['mode'] == 'N'


def read_proof(root):
    """The proofread file as accepted text, with comment anchors (character positions)."""
    body = root.find(q('body'))
    P = []; anch = {}
    def walk(el):
        for ch in el:
            tag = local(ch)
            if tag == 'pPr' or tag == 'del': continue
            if tag in ('ins',) + CONTAINERS: walk(ch)
            elif tag == 'r':
                P.extend(run_chars(ch))
            elif tag == 'commentRangeStart': anch.setdefault(ch.get(q('id')), [None, None])[0] = len(P)
            elif tag == 'commentRangeEnd': anch.setdefault(ch.get(q('id')), [None, None])[1] = len(P)
    for p in top_paragraphs(body):
        walk(p)
        ppr = p.find(q('pPr')); rp = ppr.find(q('rPr')) if ppr is not None else None
        if rp is not None and rp.find(q('del')) is not None: continue
        P.append(PM)
    return ''.join(P), anch


# ----------------------------------------------------------------------------- tracked-change writer
class Edits:
    def __init__(self): self.dele = set(); self.ins = {}; self.after = {}
    def add_before(self, v, item): self.ins.setdefault(v, []).append(item)
    def add_after(self, v, item): self.after.setdefault(v, []).append(item)


class Writer:
    def __init__(self, author, date):
        self.author = author; self.date = date; self._id = 900000

    def nid(self):
        self._id += 1; return str(self._id)

    def run(self, rpr, text, deleted=False):
        from lxml import etree
        r = etree.Element(q('r'))
        if rpr is not None: r.append(copy.deepcopy(rpr))
        t = etree.SubElement(r, q('delText' if deleted else 't')); t.text = text; t.set(XMLSPACE, 'preserve')
        return r

    def change(self, kind, child):
        from lxml import etree
        w = etree.Element(q(kind)); w.set(q('id'), self.nid()); w.set(q('author'), self.author); w.set(q('date'), self.date)
        w.append(child); return w

    def apply(self, model, edits):
        touched = set()
        for v in list(edits.dele) + list(edits.ins) + list(edits.after):
            src = model.Vsrc[v] if 0 <= v < len(model.Vsrc) else None
            if src is None: continue
            touched.add(src[0])
        for ri in sorted(touched):
            info = model.runs[ri]
            if info['special'] or info['mode'] == 'D': continue
            r = info['el']; rpr = r.find(q('rPr'))
            pieces = []
            def push(kind, s):
                if pieces and pieces[-1][0] == kind and kind != 'xml': pieces[-1] = (kind, pieces[-1][1] + s)
                else: pieces.append((kind, s))
            for off, c in enumerate(info['chars']):
                v = info['v'][off]
                for kind, x in edits.ins.get(v, []): push('ins' if kind == 'text' else 'xml', x)
                push('del' if v in edits.dele else 'keep', c)
                for kind, x in edits.after.get(v, []): push('ins' if kind == 'text' else 'xml', x)
            nodes = []
            for kind, x in pieces:
                if kind == 'keep': nodes.append(('own', self.run(rpr, x)))
                elif kind == 'del': nodes.append(('own', self.change('del', self.run(rpr, x, True))))
                elif kind == 'ins': nodes.append(('top', self.change('ins', self.run(rpr, x))))
                else: nodes.append(('top', x))
            if info['mode'] == 'N':
                parent = r.getparent(); idx = parent.index(r); parent.remove(r)
                for j, (_, n) in enumerate(nodes): parent.insert(idx + j, n)
            else:   # inside the editor's own insertion: split his <w:ins> around ours
                wrapper = info['wrapper']; parent = wrapper.getparent(); widx = parent.index(wrapper)
                before, after, seen = [], [], False
                for ch in list(wrapper):
                    if ch is r: seen = True; continue
                    (after if seen else before).append(ch)
                groups, cur = [], before[:]
                for where, n in nodes:
                    if where == 'own': cur.append(n)
                    else: groups.append(('wrap', cur)); cur = []; groups.append(('top', n))
                cur += after; groups.append(('wrap', cur))
                parent.remove(wrapper); k = widx
                for g, x in groups:
                    if g == 'top': parent.insert(k, x); k += 1
                    elif x:
                        w2 = copy.deepcopy(wrapper)
                        for ch in list(w2): w2.remove(ch)
                        w2.set(q('id'), self.nid())
                        for el in x: w2.append(el)
                        parent.insert(k, w2); k += 1
                # later runs of the same wrapper now live in a copy: re-point them
                for rj in range(ri + 1, len(model.runs)):
                    if model.runs[rj]['wrapper'] is wrapper:
                        model.runs[rj]['wrapper'] = model.runs[rj]['el'].getparent()


# ----------------------------------------------------------------------------- comments part
CT_COMMENTS = 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'
REL_COMMENTS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'


def comments_root(files):
    from lxml import etree
    if 'word/comments.xml' in files:
        return etree.fromstring(files['word/comments.xml'])
    root = etree.Element(q('comments'), nsmap={'w': W})
    # register the part
    ct = files['[Content_Types].xml'].decode('utf-8')
    if 'word/comments.xml' not in ct:
        ct = ct.replace('</Types>', '<Override PartName="/word/comments.xml" ContentType="%s"/></Types>' % CT_COMMENTS)
        files['[Content_Types].xml'] = ct.encode('utf-8')
    rels = files['word/_rels/document.xml.rels'].decode('utf-8')
    if 'comments.xml' not in rels:
        ids = [int(x) for x in re.findall(r'Id="rId(\d+)"', rels)] or [0]
        rels = rels.replace('</Relationships>', '<Relationship Id="rId%d" Type="%s" Target="comments.xml"/></Relationships>' % (max(ids) + 1, REL_COMMENTS))
        files['word/_rels/document.xml.rels'] = rels.encode('utf-8')
    return root


# ----------------------------------------------------------------------------- the merge
TOK = re.compile(r'[א-ת\w\'"״׳]+|\s+|.', re.S)
def toks(s): return [(m_.start(), m_.group()) for m_ in TOK.finditer(s)]
def key(t): return re.sub(r'[\'"״׳]', '', t)
def letters(s): return re.sub(r'[^א-ת]', '', s)
HEB_WORDS = re.compile(r'^[א-ת\'"״׳ ]+$')
PLAIN = re.compile(r'^[א-ת]{2,}$')
SKIPW = {'דף', 'שיטה', 'שורה', 'וכו', 'וגו', 'זוהר'}
CON = re.compile(r'\(\$([^)\]]*)\)\s*\[\$([^\]]*)\]')


class HagahaError(Exception):
    """An error with a message meant for the user."""


def merge(model_path, proof_path, out_path, author):
    from lxml import etree
    date = datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')

    say('קורא את הקבצים...')
    with zipfile.ZipFile(model_path) as z:
        infos = z.infolist(); files = {i.filename: z.read(i.filename) for i in infos}
    with zipfile.ZipFile(proof_path) as z:
        pdoc = z.read('word/document.xml')
        pcom_xml = z.read('word/comments.xml') if 'word/comments.xml' in z.namelist() else None

    # safety: a file that was already merged must not be merged again
    # (words would be added twice and the proofreader's comments copied twice)
    dxml = files['word/document.xml'].decode('utf-8', 'ignore')
    if re.search(r'<w:(?:ins|del)\b[^>]*w:author="%s"' % re.escape(author), dxml):
        raise HagahaError('הקובץ הערוך כבר עבר שילוב הגהה – יש בו שינויים במעקב בשם "%s".\n'
                          'שילוב נוסף יכפיל מילים והערות. יש להריץ את הכלי על הקובץ הערוך המקורי\n'
                          '(לא על קובץ ששמו מסתיים ב"עם הגהה").' % author)
    if os.path.abspath(model_path) == os.path.abspath(proof_path):
        raise HagahaError('נבחר אותו קובץ גם כקובץ הערוך וגם כקובץ המוגה.')
    mroot = etree.fromstring(files['word/document.xml'])
    m = Model(mroot); B = m.B; V = m.Vs
    P, anch = read_proof(etree.fromstring(pdoc))
    pcom = {}
    if pcom_xml is not None:
        pcom = {x.get(q('id')): x for x in etree.fromstring(pcom_xml).iter(q('comment'))}
    ctext = {k: ''.join(x.itertext()).strip() for k, x in pcom.items()}

    # --- global alignment (word tokens)
    say('משווה בין הקבצים (עלול לקחת כמה דקות)...')
    tp, tb = toks(P), toks(B)
    ops = SequenceMatcher(None, [key(t) for _, t in tp], [key(t) for _, t in tb], autojunk=False).get_opcodes()
    tp_starts = [s for s, _ in tp]; tb_starts = [s for s, _ in tb]
    def ptok(pos): return bisect.bisect_right(tp_starts, pos) - 1
    def btok(pos): return bisect.bisect_right(tb_starts, pos) - 1
    b2p = {}
    for tag, i1, i2, j1, j2 in ops:
        if tag == 'equal':
            for k in range(i2 - i1): b2p[j1 + k] = i1 + k
    p2b = {v: k for k, v in b2p.items()}

    def comments_over(a, b):
        return [ctext.get(cid, '') for cid, (s, e) in anch.items() if s is not None and e is not None and s < b and e > a]

    # --- relocated / duplicated passages: proof text that did not align, but exists elsewhere in the model
    say('מאתר קטעים שהועברו...')
    aligned = [False] * len(tp)
    for tag, i1, i2, j1, j2 in ops:
        if tag == 'equal':
            for k in range(i1, i2): aligned[k] = True
    segs = []; i = 0; n = len(tp)
    while i < n:
        if aligned[i] or not tp[i][1].strip(): i += 1; continue
        j = i; last = i
        while j < n:
            if not aligned[j]: last = j; j += 1; continue
            # look ahead: short aligned stretch (< 6 words) inside an unaligned area is noise
            k = j; words = 0
            while k < n and aligned[k] and words < 6:
                if tp[k][1].strip(): words += 1
                k += 1
            if words < 6 and k < n and not aligned[k]: j = k; continue
            break
        ps, pe = tp[i][0], tp[last][0] + len(tp[last][1])
        if len(letters(P[ps:pe])) >= 150: segs.append((ps, pe))
        i = last + 1

    bw = [(mm.start(), letters(mm.group())) for mm in re.finditer(r'\S+', B)]
    bw = [(s, w_) for s, w_ in bw if w_]
    tri = defaultdict(list)
    for k in range(len(bw) - 2): tri[(bw[k][1], bw[k + 1][1], bw[k + 2][1])].append(bw[k][0])

    def locate(ps, pe):
        ws = [(mm.start() + ps, mm.group()) for mm in re.finditer(r'\S+', P[ps:pe])]
        hits = []; probes = 0
        for k in range(len(ws) - 2):
            g = ws[k:k + 3]
            if any(re.search(r'[\'"״׳]', w_) for _, w_ in g): continue
            kk = tuple(letters(w_) for _, w_ in g)
            if not all(kk): continue
            probes += 1
            h = tri.get(kk, [])
            if len(h) == 1: hits.append(h[0])
        if len(hits) < 5 or len(hits) < 0.15 * probes: return None
        hits.sort(); med = hits[len(hits) // 2]
        cl = [h for h in hits if abs(h - med) < (pe - ps) * 2]
        if len(cl) < 5: return None
        bs, be = min(cl), max(cl)
        # stretch to paragraph-ish boundaries
        bs = max(0, B.rfind(PM, max(0, bs - 400), bs) + 1) if B.rfind(PM, max(0, bs - 400), bs) >= 0 else bs
        nxt = B.find(PM, be, be + 400); be = nxt if nxt >= 0 else be + 50
        return bs, min(be, len(B))

    DBG = os.environ.get('HAGAHA_DEBUG')
    additions = []
    pairs = []      # (ps, pe, bs, be, r_span)
    def litta_frac(a_, b_):
        """share of [a_,b_) covered by proofreader notes saying the text is NOT in the manuscript here"""
        cov = 0
        for cid, (s_, e_) in anch.items():
            if s_ is None or e_ is None: continue
            t_ = ctext.get(cid, '')
            if re.match(r'\s*(כ"ז\s*|כל זה\s*)?ליתא\s*(כאן\s*)?בכ', t_):
                cov += max(0, min(b_, e_) - max(a_, s_))
        return cov / max(1, b_ - a_)
    def ms_here(a_, b_):
        """a note saying this text IS in the manuscript at this place (moved here by the proofreader)"""
        for t_ in comments_over(a_, b_):
            if re.match(r'\s*(כ"ז\s*|כל זה\s*)?ליתא\s*(כאן\s*)?בכ', t_): continue
            if ('בכת' in t_ or 'בכ"י' in t_) and re.search(r'ליתא\s*בו?ורד|איתא|מופיע|הובא', t_): return True
        return False
    # split unaligned stretches into paragraphs, locate each in the model
    pieces = []
    for ps, pe in segs:
        cut = [ps] + [k + 1 for k in range(ps, pe) if P[k] == PM] + [pe]
        for a_, b_ in zip(cut, cut[1:]):
            while a_ < b_ and (P[a_].isspace() or P[a_] == PM): a_ += 1
            while b_ > a_ and (P[b_ - 1].isspace() or P[b_ - 1] == PM): b_ -= 1
            if len(letters(P[a_:b_])) < 150: continue
            loc = locate(a_, b_)
            if DBG: say('PIECE P%d-%d -> %s | %s' % (a_, b_, loc, P[a_:a_ + 40]))
            if loc: pieces.append([a_, b_, loc[0], loc[1]])
    merged = []
    for pc in pieces:
        if merged and pc[0] - merged[-1][1] < 300 and -400 <= pc[2] - merged[-1][3] <= 1200:
            merged[-1][1] = pc[1]; merged[-1][3] = max(merged[-1][3], pc[3])
        else: merged.append(pc)
    for ps, pe, bs, be in merged:
        j1, j2 = btok(bs), btok(be)
        cover = sum(1 for j in range(j1, j2 + 1) if j in b2p) / max(1, (j2 - j1 + 1))
        rp = [b2p[j] for j in range(j1, j2 + 1) if j in b2p]
        r_litta = bool(rp) and litta_frac(tp[min(rp)][0], tp[max(rp)][0]) > 0.5
        use = ms_here(ps, pe) or (litta_frac(ps, pe) < 0.5 and (cover < 0.5 or r_litta))
        if DBG: say('CAND P%d-%d -> B%d-%d cover=%.2f r_litta=%s ms=%s use=%s' % (ps, pe, bs, be, cover, r_litta, ms_here(ps, pe), use))
        if not use: continue
        if any(not (be <= x[2] or bs >= x[3]) for x in pairs): continue     # overlaps a passage already taken
        r_span = (tp[min(rp)][0], tp[max(rp)][0]) if rp else None
        pairs.append((ps, pe, bs, be, r_span))

    # passages that exist only in the proof (note "ליתא בוורד") -> to be added
    for cid, (s_, e_) in anch.items():
        if s_ is None or e_ is None or not (0 < e_ - s_ <= 800): continue
        if not re.search(r'ליתא\s*בו?ורד', ctext.get(cid, '')): continue
        if re.search(r'לעיל|לקמן|כאן', ctext.get(cid, '')): continue          # that is a moved passage, not an addition
        ks = range(ptok(s_), ptok(e_ - 1) + 1)
        if sum(1 for k in ks if aligned[k]) > 0.2 * len(ks): continue
        if any(x[0] <= s_ < x[1] for x in pairs): continue
        if locate(s_, e_) is None: additions.append((s_, e_))

    # --- override the alignment inside each such passage with a local alignment against the proof copy
    # Only the parts of the model passage that the relocated copy actually covers are taken from it;
    # where that copy is shorter, the corrections keep coming from the other copy.
    over_ops = []; covered = set()
    for ps, pe, bs, be, _r in pairs:
        i1 = bisect.bisect_left(tp_starts, ps); i2 = bisect.bisect_left(tp_starts, pe)
        j1 = bisect.bisect_left(tb_starts, max(0, bs - 200)); j2 = bisect.bisect_left(tb_starts, min(len(B), be + 200))
        loc_ops = [(tag, a1 + i1, a2 + i1, c1 + j1, c2 + j1) for tag, a1, a2, c1, c2 in
                   SequenceMatcher(None, [key(t) for _, t in tp[i1:i2]], [key(t) for _, t in tb[j1:j2]], autojunk=False).get_opcodes()]
        cov = set()
        for tag, a1, a2, c1, c2 in loc_ops:
            if tag == 'equal' or (tag == 'replace' and a2 - a1 <= 12 and c2 - c1 <= 12):
                cov.update(range(c1, c2))
        # ignore tiny islands of coincidental matches
        eq_words = sum(1 for o in loc_ops if o[0] == 'equal' for c in range(o[3], o[4]) if tb[c][1].strip())
        if eq_words < 20: continue
        for j in cov: b2p.pop(j, None)
        for tag, a1, a2, c1, c2 in loc_ops:
            if tag == 'equal':
                for k in range(a2 - a1): b2p[c1 + k] = a1 + k; p2b[a1 + k] = c1 + k
            if c1 in cov or (c2 > c1 and (c2 - 1) in cov) or (c1 == c2 and (c1 in cov or c1 - 1 in cov)):
                over_ops.append((tag, a1, a2, c1, c2))
        covered |= cov
    def hit(o): return o[3] in covered or (o[4] > o[3] and (o[4] - 1) in covered)
    ops = [o for o in ops if not hit(o)] + over_ops
    ptok_op = {}
    for o in ops:
        for k in range(o[1], o[2]): ptok_op[k] = o

    E = Edits(); log = []

    def vis_range(b1, b2):
        vs = [m.Bv[b] for b in range(b1, b2)]
        if not vs or any(v is None for v in vs): return None
        return vs if all(m.plain_v(v) for v in vs) else None

    def ctx(v, n=35): return V[max(0, v - n):v].replace(PM, ' / ')

    # --- 1. editor's ($x) [$y] already fixed by the proofreader
    say('מחפש תיקונים...')
    con_spans = []
    for mt in CON.finditer(V):
        s, e = mt.span(); con_spans.append((s, e))
        xs, xe = mt.span(1); ys, ye = mt.span(2)
        anyb = next((m.Vb[v] for v in range(xs, xe) if m.Vb[v] is not None), None)
        if anyb is None: continue
        ti = btok(anyb)
        if ti in b2p:
            pword = tp[b2p[ti]][1]
        else:
            prev = next((t for t in range(ti - 1, ti - 6, -1) if t in b2p), None)
            if prev is None: continue
            pi = b2p[prev] + 1
            while pi < len(tp) and not re.search(r'[א-ת]', tp[pi][1]): pi += 1
            if pi >= len(tp): continue
            pword = tp[pi][1]
        x, y = mt.group(1), mt.group(2)
        if letters(pword) == letters(y) and letters(pword) != letters(x):
            dels = [v for v in range(s, e) if not (ys <= v < ye)]
            if all(m.ok_v(v) for v in dels):
                E.dele.update(dels)
                log.append(('תיקון בסוגריים', V[s:e], y, ctx(s)))
    def in_con(v1, v2): return any(not (v2 <= s or v1 >= e) for s, e in con_spans)

    # "נצ"ל X" notes of the proofreader: the model already reads X -> leave it
    nzl = []
    for cid, (a, b) in anch.items():
        mm = re.match(r'\s*נצ"ל\s+(\S+)', ctext.get(cid, ''))
        if mm and a is not None: nzl.append((a, b if b is not None else a, letters(mm.group(1))))
    def nzl_skip(pos, lb): return any(a <= pos <= b + 1 and lb == w_ for a, b, w_ in nzl)

    # --- 2. single-word differences
    for tag, i1, i2, j1, j2 in ops:
        if tag != 'replace': continue
        pw = [t for _, t in tp[i1:i2] if t.strip()]; bwd = [(s, t) for s, t in tb[j1:j2] if t.strip()]
        if not pw or len(pw) != len(bwd): continue
        if not all(HEB_WORDS.match(t) for t in pw) or not all(HEB_WORDS.match(t) for _, t in bwd): continue
        for pword, (bpos, bword) in zip(pw, bwd):
            lp, lb = letters(pword), letters(bword)
            if lp == lb or not lp or not lb: continue
            if abs(len(lp) - len(lb)) > 1: continue                                   # abbreviation expansions
            if re.search(r"['׳]$", pword) and lb.startswith(lp): continue
            if ('"' in pword) != ('"' in bword): continue
            if nzl_skip(tp[i1][0], lb): continue
            if lp.replace('ו', '').replace('י', '') == lb.replace('ו', '').replace('י', ''): continue   # full/defective spelling
            if 'אלק' in lp and lp.replace('ק', 'ה') == lb: continue
            if lp in SKIPW or lb in SKIPW: continue                                   # headings (דף/שיטה/שורה)
            one_letter = 2 <= len(lp) == len(lb) <= 3 and sum(x_ != y_ for x_, y_ in zip(lp, lb)) == 1
            if not one_letter and SequenceMatcher(None, lp, lb).ratio() < 0.6: continue
            b1, b2 = bpos, bpos + len(bword)
            if bword.startswith("'") and not pword.startswith("'"): b1 += 1
            if bword.endswith("'") and not pword.endswith("'") and not re.search(r"['׳]$", pword): b2 -= 1
            vs = vis_range(b1, b2)
            if vs is None or in_con(vs[0], vs[-1] + 1): continue
            E.dele.update(vs); E.add_before(vs[0], ('text', pword))
            log.append(('החלפת מילה', B[b1:b2], pword, ctx(vs[0])))

    # --- 3. single words added / missing
    for tag, i1, i2, j1, j2 in ops:
        if tag == 'delete':                       # in proof only -> add
            words = [t for _, t in tp[i1:i2] if t.strip()]
            if not (1 <= len(words) <= 3) or not all(PLAIN.match(w_) for w_ in words) or any(w_ in SKIPW for w_ in words): continue
            if j1 == 0 or j1 >= len(tb): continue
            bprev = tb[j1 - 1]; bpos = bprev[0] + len(bprev[1]) - 1
            if re.search(r'[@¶(){}<>\[\]]', P[max(0, tp[i1][0] - 3): tp[i2 - 1][0] + len(tp[i2 - 1][1]) + 3]): continue
            v = m.Bv[bpos] if bpos < len(m.Bv) else None
            if v is None or not m.plain_v(v): continue
            text = ''.join(t for _, t in tp[i1:i2])
            if not text.startswith(' ') and V[v] != ' ': text = ' ' + text.lstrip()
            if text.endswith(' ') and V[v + 1:v + 2] == ' ': text = text.rstrip()
            E.add_after(v, ('text', text))
            log.append(('הוספת מילה', '', text.strip(), ctx(v + 1)))
        elif tag == 'insert':                     # in model only -> delete
            words = [t for _, t in tb[j1:j2] if t.strip()]
            if not (1 <= len(words) <= 3) or not all(PLAIN.match(w_) for w_ in words) or any(w_ in SKIPW for w_ in words): continue
            b1 = tb[j1][0]; b2 = tb[j2 - 1][0] + len(tb[j2 - 1][1])
            if re.search(r'[¶(){}<>\[\]$]', B[max(0, b1 - 3):b2 + 3]): continue
            vs = vis_range(b1, b2)
            if vs is None or in_con(vs[0], vs[-1] + 1): continue
            E.dele.update(vs)
            log.append(('מחיקת מילה', B[b1:b2].strip(), '', ctx(vs[0])))

    # mapping a proof position to the model's visible text
    def p_to_v(ppos, direction):
        t = ptok(ppos)
        if t not in p2b and t in ptok_op and ptok_op[t][0] == 'replace':
            _, i1, i2, j1, j2 = ptok_op[t]
            j = j1 if direction > 0 else j2 - 1
            while j1 <= j < j2 and not tb[j][1].strip(): j += direction
            if j1 <= j < j2:
                b = tb[j][0] if direction > 0 else tb[j][0] + len(tb[j][1]) - 1
                if m.Bv[b] is not None and m.ok_v(m.Bv[b]): return m.Bv[b]
        for step in range(0, 1500):
            tt = t + step * direction
            if tt < 0 or tt >= len(tp): break
            if tt in p2b:
                j = p2b[tt]
                off = (min(max(0, ppos - tp[tt][0]), len(tb[j][1]) - 1) if step == 0 else 0) if direction > 0 else len(tb[j][1]) - 1
                b = tb[j][0] + off
                for d in range(0, 6000):
                    bb = b + d * direction
                    if 0 <= bb < len(m.Bv) and m.Bv[bb] is not None and m.ok_v(m.Bv[bb]): return m.Bv[bb]
                return None
        return None

    # --- 4. passages found only in the proof (marked "ליתא בוורד")
    for ps, pe in additions:
        v = p_to_v(ps - 1, -1)
        txt = re.sub(r'@\d+', '', P[ps:pe]).replace(PM, ' ').strip()
        if v is not None and m.plain_v(v) and txt:
            E.add_after(v, ('text', ' ' + txt))
            log.append(('הוספת קטע', '', txt, ctx(v + 1)))

    # --- 5. comments
    croot = comments_root(files)
    cids = [int(x.get(q('id'))) for x in croot.iter(q('comment'))]
    next_cid = [max(cids + [0]) + 1]

    def anchor_comment(v1, v2, element):
        new = next_cid[0]; next_cid[0] += 1
        element.set(q('id'), str(new)); croot.append(element)
        st = etree.Element(q('commentRangeStart')); st.set(q('id'), str(new))
        en = etree.Element(q('commentRangeEnd')); en.set(q('id'), str(new))
        rr = etree.Element(q('r')); cr = etree.SubElement(rr, q('commentReference')); cr.set(q('id'), str(new))
        E.add_before(v1, ('xml', st)); E.add_after(v2, ('xml', en)); E.add_after(v2, ('xml', rr))

    copied = missed = 0
    for cid, (s, e) in sorted(anch.items(), key=lambda x: x[1][0] or 0):
        if s is None or cid not in pcom: continue
        if e is None: e = s + 1
        v1 = p_to_v(s, +1); v2 = p_to_v(max(s, e - 1), -1)
        if v1 is None: v1 = v2
        if v2 is None: v2 = v1
        if v1 is None: v1 = v2 = p_to_v(s, -1)
        if v1 is None: missed += 1; continue
        if v2 < v1: v2 = v1
        anchor_comment(v1, v2, copy.deepcopy(pcom[cid]))
        copied += 1
        log.append(('הערת מגיה', V[v1:v2 + 1][:60].replace(PM, ' / '), ctext.get(cid, ''), ''))

    # --- 6. note on relocated passages
    def strip_codes(s): return re.sub(r'<[^>]*>|\{[^}]*\}|¶', ' ', s)
    groups = []
    for ps, pe, bs, be, rs in sorted(pairs, key=lambda x: x[0]):
        if groups and ps - groups[-1][1] < 300: g = groups[-1]; groups[-1] = (g[0], pe, min(g[2], bs), max(g[3], be), g[4] or rs)
        else: groups.append((ps, pe, bs, be, rs))
    MOVE_WORDS = re.compile(r'לקמן|לעיל|בסוף|בתחילת|בד"ה|מופיע|הובא|הועבר|מהופך')
    for ps, pe, bs, be, rs in groups:
        # a move note only when the proofreader's notes speak of a move
        notes_r = comments_over(rs[0], rs[1] + 1) if rs else []
        if not (ms_here(ps, pe) or any(MOVE_WORDS.search(t_) for t_ in notes_r)): continue
        vdest = None; t = ptok(ps - 1)
        for tt in range(t, max(-1, t - 3000), -1):
            if tt not in p2b or not tp[tt][1].strip(): continue
            jj = p2b[tt]; b = tb[jj][0]
            if bs <= b < be: continue                       # the passage's own text
            run_ok, k, cur, nw = True, tt - 1, jj, 0      # demand a solid anchor: 8 matched words in a row
            while nw < 8 and k >= 0:
                if tp[k][1].strip():
                    if k not in p2b or not (0 < cur - p2b[k] <= 3): run_ok = False; break
                    cur = p2b[k]; nw += 1
                k -= 1
            if not run_ok: continue
            cur = jj                                         # then creep forward as far as the match goes
            for k in range(tt + 1, ptok(ps - 1) + 1):
                if k in p2b and 0 < p2b[k] - cur <= 6 and not (bs <= tb[p2b[k]][0] < be): cur = p2b[k]
            b = tb[cur][0] + len(tb[cur][1]) - 1
            vdest = next((m.Bv[b - d] for d in range(30) if b - d >= 0 and m.Bv[b - d] is not None and m.ok_v(m.Bv[b - d])), None)
            break
        va = next((m.Bv[b] for b in range(bs, be) if m.Bv[b] is not None and m.ok_v(m.Bv[b])), None)
        vb = next((m.Bv[b] for b in range(be - 1, bs, -1) if m.Bv[b] is not None and m.ok_v(m.Bv[b])), None)
        if DBG: say('GROUP P%d-%d B%d-%d rs=%s vdest=%s va=%s vb=%s' % (ps, pe, bs, be, rs, vdest, va, vb))
        if vdest is None or va is None or vb is None: continue
        if va <= vdest <= vb: continue
        if vdest < va and len(letters(strip_codes(V[vdest + 1:va]))) < 60: continue   # already right there
        while vdest + 1 < len(V) and not V[vdest + 1].isspace() and V[vdest + 1] != PM and m.ok_v(vdest + 1): vdest += 1
        words = strip_codes(V[max(0, vdest - 200):vdest + 1]).split()
        while words and letters(words[-1]) in ('זוהר', 'דף'): words.pop()
        text = 'בהגהה (לפי כת"י) קטע זה הועבר למקום אחר: אחרי המילים "%s"' % ' '.join(words[-6:])
        c = etree.Element(q('comment')); c.set(q('author'), author); c.set(q('date'), date); c.set(q('initials'), author[:1])
        pp = etree.SubElement(c, q('p')); r0 = etree.SubElement(pp, q('r')); t0 = etree.SubElement(r0, q('t')); t0.text = text
        anchor_comment(va, vb, c)
        log.append(('קטע שהועבר', V[va:va + 60].replace(PM, ' / '), text, ''))

    # --- write
    say('כותב את הקובץ החדש...')
    Writer(author, date).apply(m, E)
    files['word/document.xml'] = etree.tostring(mroot, xml_declaration=True, encoding='UTF-8', standalone=True)
    files['word/comments.xml'] = etree.tostring(croot, xml_declaration=True, encoding='UTF-8', standalone=True)
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as z:
        names = [i.filename for i in infos]
        for name in names:
            if name.endswith('/'): continue
            z.writestr(name, files[name])
        for name in files:
            if name not in names: z.writestr(name, files[name])

    report = os.path.splitext(out_path)[0] + ' - דוח.csv'
    with open(report, 'w', encoding='utf-8-sig', newline='') as f:
        w_ = csv.writer(f)
        w_.writerow(['סוג', 'בקובץ הערוך', 'בהגהה / תוצאה', 'הקשר (המילים שלפני)'])
        for row in log: w_.writerow(row)

    counts = defaultdict(int)
    for row in log: counts[row[0]] += 1
    summary = '\n'.join('  %s: %d' % (k, v) for k, v in counts.items())
    msg = ('הסתיים!\n\nקובץ חדש: %s\nדוח שינויים: %s\n\n%s' % (out_path, report, summary)
           + ('\n  הערות שלא נמצא להן מקום: %d' % missed if missed else ''))
    say('\n' + msg)
    if GUI:
        try:
            import tkinter as tk
            from tkinter import messagebox
            r_ = tk.Tk(); r_.withdraw(); r_.attributes('-topmost', True)
            messagebox.showinfo('שילוב הגהה', msg, parent=r_); r_.destroy()
        except Exception:
            pass


# ----------------------------------------------------------------------------- entry point
def main():
    global GUI
    if hasattr(sys.stdout, 'reconfigure'):
        try: sys.stdout.reconfigure(encoding='utf-8')
        except Exception: pass
    ap = argparse.ArgumentParser(description='שילוב הגהה בקובץ ערוך, במעקב אחר שינויים')
    ap.add_argument('model', nargs='?', help='הקובץ הערוך (docx)')
    ap.add_argument('proof', nargs='?', help='הקובץ המוגה (docx)')
    ap.add_argument('-o', '--output', help='קובץ הפלט')
    ap.add_argument('--author', default='הגהה', help='שם הכותב של השינויים במעקב')
    a = ap.parse_args()

    if not a.model or not a.proof:
        GUI = True
        try:
            import tkinter as tk
            from tkinter import filedialog
            root = tk.Tk(); root.withdraw()
            root.attributes('-topmost', True); root.lift(); root.update()
            ft = [('Word', '*.docx')]
            say('נפתח חלון לבחירת הקובץ הערוך...  (Choose the EDITED file)')
            a.model = a.model or filedialog.askopenfilename(parent=root, title='1. בחר את הקובץ הערוך (המודל)', filetypes=ft)
            if not a.model: sys.exit(0)
            say('נפתח חלון לבחירת הקובץ המוגה...  (Choose the PROOFREAD file)')
            a.proof = a.proof or filedialog.askopenfilename(parent=root, title='2. בחר את הקובץ המוגה', filetypes=ft,
                                                            initialdir=os.path.dirname(a.model))
            if not a.proof: sys.exit(0)
            root.destroy()
        except Exception:
            GUI = False
            # fallback: drag the file into this window and press Enter
            def ask(msg):
                say(msg)
                return input('> ').strip().strip('"').strip()
            a.model = a.model or ask('\n1. Drag the EDITED Word file into this window, then press Enter\n   (גרור לכאן את הקובץ הערוך ולחץ Enter)')
            a.proof = a.proof or ask('\n2. Drag the PROOFREAD Word file into this window, then press Enter\n   (גרור לכאן את הקובץ המוגה ולחץ Enter)')
    ensure_lxml()
    for pth, what in ((a.model, 'הקובץ הערוך'), (a.proof, 'הקובץ המוגה')):
        if not os.path.isfile(pth): fail('%s לא נמצא: %s' % (what, pth))
        if not pth.lower().endswith('.docx'):
            fail('%s צריך להיות בפורמט docx. פתח אותו ב-Word ושמור בשם כ"מסמך Word (*.docx)".\n%s' % (what, pth))
    out = a.output or os.path.splitext(a.model)[0] + ' - עם הגהה.docx'
    if os.path.abspath(out) in (os.path.abspath(a.model), os.path.abspath(a.proof)):
        fail('קובץ הפלט לא יכול להיות אחד מקובצי המקור.')
    try:
        merge(a.model, a.proof, out, a.author)
    except HagahaError as e:
        fail(str(e))
    except PermissionError:
        fail('לא ניתן לכתוב את %s. אולי הוא פתוח ב-Word? סגור אותו ונסה שוב.' % out)


if __name__ == '__main__':
    main()
