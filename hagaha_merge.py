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
  * כשהמגיה עבד במעקב אחר שינויים: כל תיקון שלו נבדק ומוכנס בנפרד – כולל הוספות ומחיקות
    ארוכות ופסקאות שלמות. שינויים של כותב בשם "מחשב" (עריכת מחשב) אינם נחשבים הגהה.
  * מילים וקטעים שנוספו או חסרים בהגהה – נוספים / נמחקים.
  * קטע קצר שמופיע רק בהגהה ומסומן בהערה "ליתא בוורד" – נוסף.
  * קטע שהמגיה העביר למקום אחר (לפי כתב היד) – נשאר במקומו, ונוספת עליו הערת סקירה
    שמציינת לאן הועבר. התיקונים לקטע נלקחים מהעותק שבמקום החדש (זה שנבדק מול כת"י).
  * הערות הסקירה של המגיה מועתקות לקובץ החדש, כל אחת למקום המתאים.

הבדלים שנובעים מעבודת העורך עצמה לא משתנים: פיסוק, קודים (<דה> {מז} וכו'),
פתיחת ראשי תיבות, כתיב מלא/חסר, אלקים/אלהים, מראי מקומות.

הקובץ הערוך המקורי לא משתנה. בנוסף נוצר דוח (קובץ CSV שנפתח באקסל): קודם התיקונים שלא שולבו
ולמה, ואחריהם כל מה ששולב. כותבים "כן" בעמודה "להוסיף" ליד תיקון שרוצים להכניס, ומריצים שוב
עם הדוח המסומן (‎--marks) – התיקונים המסומנים ייכנסו.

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
      --marks "דוח.csv"    דוח מסומן מהרצה קודמת: תיקונים עם "כן" בעמודה "להוסיף" ייכנסו
      --ignore-authors "מחשב"  כותבים שהשינויים שלהם בקובץ המוגה אינם הגהה

ההשוואה עצמה לוקחת כמה דקות בקובץ ארוך – זה תקין.
"""

import sys, os, re, io, copy, bisect, csv, zipfile, datetime, argparse
from difflib import SequenceMatcher
from collections import defaultdict, Counter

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
    def __init__(self): self.dele = set(); self.ins = {}; self.after = {}; self.paras = []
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
        from lxml import etree
        # new paragraphs go before the paragraph that holds a given character; find those paragraphs first
        para_jobs = []
        for v, text in edits.paras:
            src = model.Vsrc[v] if 0 <= v < len(model.Vsrc) else None
            if src is None: continue
            el = model.runs[src[0]]['el']
            while el is not None and el.tag != q('p'): el = el.getparent()
            if el is not None: para_jobs.append((el, text, model.runs[src[0]]['el'].find(q('rPr'))))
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
        for p, text, rpr in para_jobs:
            newp = etree.Element(q('p'))
            ppr = p.find(q('pPr'))
            ppr = copy.deepcopy(ppr) if ppr is not None else etree.Element(q('pPr'))
            for old in ppr.findall(q('pPrChange')) + ppr.findall(q('sectPr')): ppr.remove(old)
            prp = ppr.find(q('rPr'))
            if prp is None: prp = etree.SubElement(ppr, q('rPr'))
            for old in prp.findall(q('ins')) + prp.findall(q('del')): prp.remove(old)
            mark = etree.Element(q('ins')); mark.set(q('id'), self.nid()); mark.set(q('author'), self.author); mark.set(q('date'), self.date)
            prp.insert(0, mark)
            newp.append(ppr)
            newp.append(self.change('ins', self.run(rpr, text)))
            p.addprevious(newp)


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


NAMES = re.compile(r'הוי"ה|יהו"[דה]|אלהי|אלדי|אלקי|אדנ"י|אה"י|אהי"ה|יה"ו|יְהֶוִ"ד|שד"י|צבאו')
WCH = re.compile(r'[\u05d0-\u05ea\'"\u05f3\u05f4]')
QUOTE = re.compile(r'[\'"\u05f3\u05f4]')
DEFAULT_IGNORE = ('מחשב',)          # authors whose tracked changes are machine edits, not proofreading


def spelling_only(a, b):
    """True if a and b differ only by ו/י inserted inside the word (full vs. defective spelling).
    A swap ו<->י (היא/הוא), a ו at the start (ומתלבש) or at the end (מנרתקו), and plural endings
    (בחינת/בחינות) are real differences."""
    la, lb = letters(a), letters(b)
    if la == lb or len(la) == len(lb):
        return False
    s, l = (la, lb) if len(la) < len(lb) else (lb, la)
    if l[0] != s[0] or l[-1] != s[-1]:
        return False
    if l.endswith('ות') and not s.endswith('ות'):
        return False
    if l.endswith('יה') and not s.endswith('יה'):
        return False
    i = 0
    for ch in l:
        if i < len(s) and ch == s[i]:
            i += 1
        elif ch not in 'וי':
            return False
    return i == len(s)



def _acr(a, ws):
    """can the abbreviation letters a be read as the start letters of the words ws (each word giving one or more)"""
    if not ws: return not a
    w = ws[0]
    for k in range(min(len(w), len(a)), 0, -1):
        if w[:k] == a[:k] and _acr(a[k:], ws[1:]): return True
    return False


def fits(ed, pr):
    """does the editor's wording ed fit the proofreader's wording pr: the same, a spelling variant,
    or an expansion / abbreviation of it that reads the same word"""
    ew = [letters(w) for w in ed.split() if letters(w)]
    pw = [w for w in pr.split() if letters(w)]
    if not ew or not pw: return False
    if ew == [letters(w) for w in pw]: return True
    ewr = [w for w in ed.split() if letters(w)]
    if len(ewr) == 1 == len(pw) and ewr[0].rstrip().endswith(("'", '\u05f3')) and not QUOTE.search(pw[0]) \
            and len(letters(pw[0])) >= 2 and ew[0].startswith(letters(pw[0])): return True   # וגו' / וג (its ' outside the change)
    if len(ew) == len(pw) and all(spelling_only(a, b) or a == letters(b) for a, b in zip(ew, pw)): return True
    def side(short, long_):
        # short has abbreviations; long_ is plain words
        sw = short.split(); lw = [letters(w) for w in long_.split() if letters(w)]
        i = 0
        for w in sw:
            L = letters(w)
            if not L: continue
            if '"' in w or '\u05f4' in w:                       # acronym: one or more words
                ok = False
                for n in range(len(lw) - i, 0, -1):
                    if _acr(L, lw[i:i + n]): i += n; ok = True; break
                if not ok: return False
            elif w.rstrip().endswith(("'", '\u05f3')):         # cut word: וג' = וגו', וגומר
                if i >= len(lw) or not lw[i].startswith(L): return False
                i += 1
            else:
                if i >= len(lw) or not (lw[i] == L or spelling_only(lw[i], L)): return False
                i += 1
        return i == len(lw)
    return side(pr, ed) or side(ed, pr)

def read_proof_atoms(root):
    """The proofread file as a stream of characters with their tracked-change history:
    (char, inserted_by, deleted_by) – an empty string where there is none. Text that one author inserted
    and another deleted has both. Comment anchors are atom indices."""
    body = root.find(q('body'))
    atoms = []; anch = {}
    def walk(el, ia, da):
        for ch in el:
            tag = local(ch)
            if tag == 'pPr': continue
            if tag == 'ins': walk(ch, ch.get(q('author')) or '?', da)
            elif tag == 'del': walk(ch, ia, ch.get(q('author')) or '?')
            elif tag in CONTAINERS: walk(ch, ia, da)
            elif tag == 'r':
                for c in run_chars(ch): atoms.append((c, ia, da))
            elif tag == 'commentRangeStart': anch.setdefault(ch.get(q('id')), [None, None])[0] = len(atoms)
            elif tag == 'commentRangeEnd': anch.setdefault(ch.get(q('id')), [None, None])[1] = len(atoms)
    for p in top_paragraphs(body):
        walk(p, '', '')
        ppr = p.find(q('pPr')); rp = ppr.find(q('rPr')) if ppr is not None else None
        ia = da = ''
        if rp is not None and rp.find(q('ins')) is not None: ia = rp.find(q('ins')).get(q('author')) or '?'
        if rp is not None and rp.find(q('del')) is not None: da = rp.find(q('del')).get(q('author')) or '?'
        atoms.append((PM, ia, da))
    return atoms, anch


class Aligner:
    """Word alignment of a proof text against the model's base text, with position mapping."""
    def __init__(self, P, m):
        self.P, self.m = P, m
        self.tp, self.tb = toks(P), toks(m.B)
        self.ops = SequenceMatcher(None, [key(t) for _, t in self.tp], [key(t) for _, t in self.tb], autojunk=False).get_opcodes()
        self.tp_starts = [s for s, _ in self.tp]; self.tb_starts = [s for s, _ in self.tb]
        self.p2b = {}
        for tag, i1, i2, j1, j2 in self.ops:
            if tag == 'equal':
                for k in range(i2 - i1): self.p2b[i1 + k] = j1 + k
        self.op_of = {}
        for o in self.ops:
            for k in range(o[1], o[2]): self.op_of[k] = o

    def ptok(self, pos): return bisect.bisect_right(self.tp_starts, pos) - 1

    def words(self, a, b):
        """indices of the non-space tokens of P that overlap [a, b)"""
        i = max(0, self.ptok(a)); out = []
        while i < len(self.tp) and self.tp[i][0] < b:
            s, t = self.tp[i]
            if s + len(t) > a and t.strip(): out.append(i)
            i += 1
        return out

    def p_to_v(self, ppos, direction):
        m, tp, tb, p2b = self.m, self.tp, self.tb, self.p2b
        t = self.ptok(ppos)
        if t not in p2b and t in self.op_of and self.op_of[t][0] == 'replace':
            _, i1, i2, j1, j2 = self.op_of[t]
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


class VAligner:
    """Word alignment of a proof text against the edited file's final (visible) text."""
    def __init__(self, P, m):
        self.P, self.m = P, m
        self.tp, self.tb = toks(P), toks(m.Vs)
        self.ops = SequenceMatcher(None, [key(t) for _, t in self.tp], [key(t) for _, t in self.tb], autojunk=False).get_opcodes()
        self.tp_starts = [s for s, _ in self.tp]
        self.p2b = {}
        for tag, i1, i2, j1, j2 in self.ops:
            if tag == 'equal':
                for k in range(i2 - i1): self.p2b[i1 + k] = j1 + k

    ptok = Aligner.ptok
    words = Aligner.words

    def p_to_v(self, ppos, direction):
        m, tp, tb, p2b = self.m, self.tp, self.tb, self.p2b
        t = self.ptok(ppos)
        for step in range(0, 1500):
            tt = t + step * direction
            if tt < 0 or tt >= len(tp): break
            if tt in p2b:
                j = p2b[tt]
                off = (min(max(0, ppos - tp[tt][0]), len(tb[j][1]) - 1) if step == 0 else 0) if direction > 0 else len(tb[j][1]) - 1
                v = tb[j][0] + off
                for d in range(0, 3000):
                    vv = v + d * direction
                    if 0 <= vv < len(m.Vs) and m.ok_v(vv): return vv
                return None
        return None


def strip_codes(s): return re.sub(r'<[^>]*>|\{[^}]*\}|\u00b6', ' ', s)


def write_output(files, infos, mroot, croot, m, E, author, date, out_path, log, missed, mode_note=''):
    from lxml import etree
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

    rows = []
    for r in log:
        if len(r) == 4: r = (r[0], 'שולב', r[1], r[2], r[3], '')
        if len(r) == 6: r = tuple(r) + ('',)
        if len(r) == 7: r = tuple(r) + ('',)
        rows.append(r)
    # what was not merged first, so it is the first thing seen in the report
    rows.sort(key=lambda r: (r[1] != 'לא שולב', r[0] == 'הערת מגיה'))
    report = os.path.splitext(out_path)[0] + ' - דוח.csv'
    with open(report, 'w', encoding='utf-8-sig', newline='') as f:
        w_ = csv.writer(f)
        w_.writerow(['להוסיף', 'מזהה', 'סוג', 'סטטוס', 'בקובץ הערוך', 'בהגהה / תוצאה', 'הקשר (המילים שלפני)', 'סיבה', 'הקשר (המילים שאחרי)'])
        for row in rows: w_.writerow(['', row[6]] + list(row[:6]) + [row[7]])

    merged = defaultdict(int); notm = defaultdict(int)
    for r in rows:
        (merged if r[1] != 'לא שולב' else notm)[r[0]] += 1
    summary = '\n'.join('  %s: %d' % (k, v) for k, v in merged.items())
    if notm:
        summary += '\n\nלא שולבו (מפורט בדוח):\n' + '\n'.join('  %s: %d' % (k, v) for k, v in notm.items())
    msg = ('הסתיים!%s\n\nקובץ חדש: %s\nדוח שינויים: %s\n\n%s' % (mode_note, out_path, report, summary)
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


def _xlsx_rows(path):
    """rows of every sheet of an .xlsx file, as lists of strings (no extra packages needed)"""
    from lxml import etree
    X = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    z = zipfile.ZipFile(path); names = z.namelist(); shared = []
    if 'xl/sharedStrings.xml' in names:
        for si in etree.fromstring(z.read('xl/sharedStrings.xml')).iter(X + 'si'):
            shared.append(''.join(t.text or '' for t in si.iter(X + 't')))
    out = []
    for n in sorted(x for x in names if x.startswith('xl/worksheets/sheet') and x.endswith('.xml')):
        for row in etree.fromstring(z.read(n)).iter(X + 'row'):
            cells = {}
            for c in row.iter(X + 'c'):
                ref = c.get('r', ''); col = 0
                for ch in re.match(r'[A-Z]*', ref).group(): col = col * 26 + ord(ch) - 64
                v = c.find(X + 'v'); t = c.get('t')
                if t == 's' and v is not None: val = shared[int(v.text)]
                elif t == 'inlineStr': val = ''.join(x.text or '' for x in c.iter(X + 't'))
                elif t == 'b' and v is not None: val = 'TRUE' if v.text == '1' else ''
                else: val = v.text if v is not None else ''
                cells[col] = val or ''
            if cells: out.append([cells.get(i, '') for i in range(1, max(cells) + 1)])
    return out


def read_marks(path):
    """ids of the corrections marked in the report's "להוסיף" column"""
    if path.lower().endswith('.xlsx'):
        rows = _xlsx_rows(path)
    else:
        rows = None
        for enc in ('utf-8-sig', 'cp1255'):
            try:
                with open(path, encoding=enc, newline='') as f: rows = list(csv.reader(f)); break
            except UnicodeDecodeError:
                continue
        if rows is None: raise HagahaError('לא ניתן לקרוא את הדוח המסומן: ' + path)
    ids = set(); col_m = col_i = None
    for r in rows:
        if col_m is None:
            if 'להוסיף' in r and 'מזהה' in r: col_m, col_i = r.index('להוסיף'), r.index('מזהה')
            continue
        if len(r) <= max(col_m, col_i): continue
        mark = (r[col_m] or '').strip().lower()
        if mark and mark not in ('לא', 'no', 'false', '0', 'n'):
            try: ids.add(int(float(r[col_i])))
            except ValueError: pass
    if col_m is None: raise HagahaError('בדוח המסומן לא נמצאו העמודות "להוסיף" ו"מזהה".')
    return ids


def merge_tracked(files, infos, mroot, m, atoms, anch, pcom, ctext, out_path, author, date, is_proof, forced=frozenset()):
    """The proofread file holds the proofreader's corrections as tracked changes: apply each one to the model."""
    from lxml import etree
    B, V = m.B, m.Vs
    # Other authors' changes (e.g. a machine edit) are taken as accepted or as rejected, whichever brings
    # the proof closer to the edited file's own source text; the proofreader's changes are what we apply.
    def text_of(side, others):
        def acc(a): return (side == 'new') if is_proof(a) else others
        return [(not ia or acc(ia)) and (not da or not acc(da)) for c, ia, da in atoms]
    bw = [key(t) for _, t in toks(V) if t.strip()]
    best = None
    for others in (False, True):
        inc = text_of('base', others)
        cand = [key(t) for _, t in toks(''.join(c for (c, ia, da), x in zip(atoms, inc) if x)) if t.strip()]
        # compare a stretch of words from the middle of the text with the edited file's source
        mid = len(cand) // 2; a0 = max(0, mid - 1500); seg = cand[a0:a0 + 3000]
        r0 = int(a0 * len(bw) / max(1, len(cand)))
        sc = sum(b.size for b in SequenceMatcher(None, seg, bw[max(0, r0 - 1000):r0 + 4000], autojunk=False).get_matching_blocks())
        if best is None or sc > best[0]: best = (sc, others, inc)
    others = best[1]; inc_b = best[2]; inc_n = text_of('new', others)
    opos = [0] * (len(atoms) + 1); o = []
    for i, (c, ia, da) in enumerate(atoms):
        opos[i] = len(o)
        if inc_b[i]: o.append(c)
    opos[len(atoms)] = len(o)
    O = ''.join(o)                                  # the proof before the proofreader's changes

    say('משווה בין הקבצים (עלול לקחת כמה דקות)...')
    al = VAligner(O, m); tp, tb = al.tp, al.tb

    # --- the proofreader's corrections, each widened to whole words
    idx = [i for i, (c, ia, da) in enumerate(atoms) if inc_b[i] != inc_n[i] and c != PM]
    regions = []
    for i in idx:
        s = i
        while s > 0 and WCH.match(atoms[s - 1][0]): s -= 1
        e = i + 1
        while e < len(atoms) and WCH.match(atoms[e][0]): e += 1
        if regions and s <= regions[-1][1]: regions[-1][1] = max(regions[-1][1], e)
        else: regions.append([s, e])
    def para_after(e):
        k = e
        while k < len(atoms) and atoms[k][0] != PM and not WCH.match(atoms[k][0]) and inc_n[k] and not inc_b[k]: k += 1
        return k if k < len(atoms) and atoms[k][0] == PM and inc_n[k] and not inc_b[k] else None
    units = []
    for s, e in regions:
        old = ''.join(atoms[i][0] for i in range(s, e) if inc_b[i])
        new = ''.join(atoms[i][0] for i in range(s, e) if inc_n[i])
        if letters(old) == letters(new): continue                       # punctuation only: the editor's domain
        units.append({'id': len(units) + 1, 'os': opos[s], 'oe': opos[e], 'old': old, 'new': new, 'ins_at': opos[s], 'para': para_after(e),
                      'at_par_start': s == 0 or atoms[s - 1][0] == PM})

    E = Edits(); log = []; used = set()
    def e_at(u): return u['para'] if u['at_par_start'] else None
    def ctx_o(pos, n=35): return O[max(0, pos - n):pos].replace(PM, ' / ')
    def ctx_v(v, n=35): return V[max(0, v - n):v].replace(PM, ' / ')
    def after_o(u, n=35): return O[u.get('oe', u['os']):u.get('oe', u['os']) + n].replace(PM, ' / ')
    def skip(u, kind, reason, model_txt=''):
        log.append((kind, 'לא שולב', model_txt or u['old'].strip(), u['new'].strip() or '(נמחק)', ctx_o(u['os']), reason, u['id'], after_o(u)))
    def done(u, kind, status, model_txt, proof_txt, ctx, reason=''):
        if u['id'] in forced and status == 'שולב': reason = (reason + ' ' if reason else '') + '(לפי סימון בדוח)'
        log.append((kind, status, model_txt, proof_txt, ctx, reason, u['id'], after_o(u)))

    con = [(mt.span(), mt.span(1), mt.span(2), mt.group(1), mt.group(2)) for mt in CON.finditer(V)]

    # --- moves: a long passage deleted in one place and inserted in another
    longdel = [u for u in units if len(letters(u['old'])) >= 100 and len(letters(u['new'])) < 0.2 * len(letters(u['old']))]
    longins = [u for u in units if len(letters(u['new'])) >= 100 and len(letters(u['old'])) < 0.2 * len(letters(u['new']))]
    moves = []
    for ui in longins:
        best, br = None, 0.0
        for ud in longdel:
            if ud.get('moved'): continue
            r = SequenceMatcher(None, letters(ui['new']), letters(ud['old']), autojunk=False)
            if r.real_quick_ratio() < 0.7 or r.quick_ratio() < 0.7: continue
            rr = r.ratio()
            if rr > br: best, br = ud, rr
        if best is not None and br >= 0.75:
            ui['moved'] = best['moved'] = True
            moves.append((best, ui, br))

    def local_js(ws):
        """the words ws were not matched one by one: look for the same words in the edited file between the
        nearest matched words on either side"""
        lo = next((w for w in range(ws[0] - 1, max(-1, ws[0] - 60), -1) if w in al.p2b), None)
        hi = next((w for w in range(ws[-1] + 1, min(len(tp), ws[-1] + 60)) if w in al.p2b), None)
        if lo is None or hi is None: return None
        j1, j2 = al.p2b[lo] + 1, al.p2b[hi]
        if j2 - j1 > 80: return None
        want = [key(tp[w][1]) for w in ws]
        cand = [j for j in range(j1, j2) if tb[j][1].strip()]
        for k in range(len(cand) - len(want) + 1):
            seq = cand[k:k + len(want)]
            if [key(tb[j][1]) for j in seq] == want and all(seq[i + 1] - seq[i] == ws[i + 1] - ws[i] for i in range(len(seq) - 1)):
                return seq
        return None

    def v_span(os_, oe_):
        """positions in the edited file's text of the source text O[os_:oe_], or a reason why not"""
        ws = al.words(os_, oe_)
        if not ws: return None, 'לא נמצא המקום בקובץ הערוך'
        js = [al.p2b.get(w) for w in ws]
        if None in js or any(js[k + 1] - js[k] != ws[k + 1] - ws[k] for k in range(len(js) - 1)):
            js = local_js(ws)
            if js is None: return None, 'בקובץ הערוך נוסח שונה במקום הזה'
        v1, v2 = tb[js[0]][0], tb[js[-1]][0] + len(tb[js[-1]][1])
        vs = list(range(v1, v2))
        if not all(m.ok_v(v) for v in vs): return None, 'העורך שינה את המקום הזה'
        return vs, ''

    def in_con(v1, v2):
        return next((c for c in con if not (v2 <= c[0][0] or v1 >= c[0][1])), None)

    def now_range(os_, oe_):
        ws = al.words(os_, oe_)
        if not ws: return None
        lo = next((w for w in range(ws[0] - 1, max(-1, ws[0] - 60), -1) if w in al.p2b), None)
        hi = next((w for w in range(ws[-1] + 1, min(len(tp), ws[-1] + 60)) if w in al.p2b), None)
        if lo is None or hi is None: return None
        vl = tb[al.p2b[lo]][0] + len(tb[al.p2b[lo]][1]); vr = tb[al.p2b[hi]][0]
        return (vl, vr) if 0 <= vr - vl <= 400 else None

    def now_text(os_, oe_):
        """what the edited file shows where O[os_:oe_] stood"""
        ws = al.words(os_, oe_)
        if not ws: return None
        lo = next((w for w in range(ws[0] - 1, max(-1, ws[0] - 60), -1) if w in al.p2b), None)
        hi = next((w for w in range(ws[-1] + 1, min(len(tp), ws[-1] + 60)) if w in al.p2b), None)
        if lo is None or hi is None: return None
        vl = tb[al.p2b[lo]][0] + len(tb[al.p2b[lo]][1]); vr = tb[al.p2b[hi]][0]
        if vr - vl > 400 or vr < vl: return None
        return V[vl:vr]

    say('משלב את תיקוני המגיה...')
    # Inside each correction only the words that changed are replaced, so the editor's punctuation stays;
    # none of the proofreader's punctuation goes in.
    def wlist(text, base):
        out = []
        for mm in re.finditer(r"[\u05d0-\u05ea'\"\u05f3\u05f4]+", text):
            w_ = mm.group(); st = mm.start()
            while w_ and QUOTE.match(w_[0]): w_ = w_[1:]; st += 1
            if letters(w_): out.append((base + st, base + st + len(w_), w_))
        return out
    subs = []; nid_ = [0]
    def add_sub(os_, oe_, old, new, para=None, at_start=False):
        nid_[0] += 1
        subs.append({'id': nid_[0], 'os': os_, 'oe': oe_, 'old': old, 'new': new, 'para': para, 'at_par_start': at_start})
    for u in units:
        if u.get('moved'): continue
        ow = wlist(u['old'], u['os']); nw = [w_ for _, _, w_ in wlist(u['new'], 0)]
        if not ow:
            if nw:
                txt = ' '.join(nw)
                if len(nw) > 3:
                    # a whole passage the proofreader added: his punctuation inside it stays (not at its edges)
                    raw = re.sub(r'\s+', ' ', u['new']).strip()
                    a_ = re.search(r"[\u05d0-\u05ea]", raw); b_ = list(re.finditer(r"[\u05d0-\u05ea]['\"\u05f3\u05f4]?", raw))
                    if a_ and b_:
                        raw = raw[a_.start():b_[-1].end()]
                        if [letters(w) for w in raw.split() if letters(w)] == [letters(w) for w in nw]: txt = raw
                add_sub(u['os'], u['os'], '', txt, u['para'], u['at_par_start'])
            continue
        for tag, i1, i2, j1, j2 in SequenceMatcher(None, [letters(w_) for _, _, w_ in ow], [letters(w_) for w_ in nw], autojunk=False).get_opcodes():
            if tag == 'equal': continue
            if i1 == i2:                                   # words added between two old words
                pos = ow[i1 - 1][1] if i1 > 0 else ow[0][0]
                add_sub(pos, pos, '', ' '.join(nw[j1:j2]))
            else:
                add_sub(ow[i1][0], ow[i2 - 1][1], O[ow[i1][0]:ow[i2 - 1][1]], ' '.join(nw[j1:j2]))

    PROT = set()
    for mm in re.finditer(r'<[^<>]*>(?:\([^()]*\))?|\{[^{}]*\}', V):
        PROT.update(range(mm.start(), mm.end()))
    def fits_around(x0, x1, nc):
        """does some stretch of up to 4 words around [x0, x1) read as the proofreader's wording nc"""
        b0 = max(0, x0 - 60)
        ws_ = [(b0 + mm.start(), b0 + mm.end()) for mm in re.finditer(r"[\u05d0-\u05ea][\u05d0-\u05ea'\"\u05f3\u05f4]*", V[b0:x1 + 60])]
        ks = [i for i, w in enumerate(ws_) if w[1] > x0 and w[0] < x1]
        if not ks: return False
        for i0 in range(max(0, ks[0] - 3), ks[0] + 1):
            for i1 in range(ks[-1] + 1, min(len(ws_), ks[-1] + 4) + 1):
                if fits(' '.join(V[x:y] for x, y in ws_[i0:i1]), nc): return True
        return False

    def editor_swap(vl, vr, oc):
        """the editor's tracked word near [vl, vr) that replaced the proofreader's old word oc
        (found by what the editor deleted next to it), or None"""
        w0 = max(0, vl - 30); best = None; bs = 0
        for mm in re.finditer(r"[\u05d0-\u05ea][\u05d0-\u05ea'\"\u05f3\u05f4]*", V[w0:vr + 30]):
            t = (w0 + mm.start(), w0 + mm.end())
            if set(range(*t)) & PROT or set(range(*t)) & used or PM in V[t[0]:t[1]]: continue
            if not all(m.ok_v(v) for v in range(*t)) or all(m.plain_v(v) for v in range(*t)): continue
            own = {m.Vsrc[v][0] for v in range(*t) if m.Vsrc[v] is not None}
            rd = 0
            for step in (-1, 1):
                ri = min(own) if step < 0 else max(own); k = ri + step; acc = ''
                while 0 <= k < len(m.runs) and abs(k - ri) <= 4:
                    if m.runs[k]['mode'] == 'D':
                        acc = (''.join(m.runs[k]['chars']) + acc) if step < 0 else (acc + ''.join(m.runs[k]['chars']))
                        rd = max(rd, SequenceMatcher(None, letters(acc), letters(oc)).ratio() - 0.05 * abs(k - ri))
                    elif k not in own and letters(strip_codes(''.join(m.runs[k]['chars']))): break
                    k += step
            if rd < 0.75: continue
            sc = rd + 0.5 * SequenceMatcher(None, letters(V[t[0]:t[1]]), letters(oc)).ratio() - 0.004 * max(0, vl - t[1], t[0] - vr)
            if sc > bs: best, bs = t, sc
        return best

    for u in subs:
        oc, nc = u['old'].strip(), u['new'].strip()
        if oc and not letters(strip_codes(oc)):
            oc = ''; u = dict(u, oe=u['os'])      # only the editor's codes stood here: an addition
        force = u['id'] in forced
        nwords, owords = len(nc.split()), len(oc.split())
        kind = ('הוספה ארוכה' if nwords > 3 else 'הוספת מילה') if not oc else (
               ('מחיקה ארוכה' if owords > 3 else 'מחיקת מילה') if not nc else ('החלפת קטע' if max(nwords, owords) > 3 else 'החלפת מילה'))
        # holy names: only a short replacement of a name keeps the editor's form; additions go in whole
        if not force and oc and nc and owords <= 3 and nwords <= 3 and (NAMES.search(oc) or NAMES.search(nc)):
            skip(u, 'שמות קודש', 'שמות קודש נשארים כפי שהעורך כתב'); continue
        os_, oe_ = u['os'], u['oe']
        if not oc:
            new_para = e_at(u) is not None
            ws = al.words(max(0, os_ - 300), os_)
            nx = al.words(os_, os_ + 300)
            prev_m = next((w for w in reversed(ws[-30:]) if w in al.p2b), None)
            next_m = next((w for w in nx[:30] if w in al.p2b), None)
            if new_para and next_m is not None:
                # a whole paragraph that the proofreader added: a new paragraph before the next one
                v = tb[al.p2b[next_m]][0]
                while v > 0 and V[v - 1] != PM: v -= 1
                if m.Vsrc[v] is None or ('p', v) in used:
                    skip(u, kind, 'לא נמצא המקום בקובץ הערוך'); continue
                E.paras.append((v, nc)); used.add(('p', v))
                done(u, 'הוספת פסקה', 'שולב', '', nc, ctx_v(v)); continue
            ok = prev_m is not None and next_m is not None and prev_m == (ws[-1] if ws else None)
            if ok:
                vgap = V[tb[al.p2b[prev_m]][0] + len(tb[al.p2b[prev_m]][1]):tb[al.p2b[next_m]][0]]
                ok = al.p2b[next_m] > al.p2b[prev_m] and not letters(strip_codes(vgap)) and next_m == (nx[0] if nx else None)
            if force and prev_m is not None and next_m is not None and al.p2b[next_m] > al.p2b[prev_m]:
                g1 = tb[al.p2b[prev_m]][0] + len(tb[al.p2b[prev_m]][1]); g2 = tb[al.p2b[next_m]][0]
                gt = [(g1 + mm.start(), g1 + mm.end()) for mm in re.finditer(r"[\u05d0-\u05ea][\u05d0-\u05ea'\"\u05f3\u05f4]*", V[g1:g2])]
                gt = [(x, y) for x, y in gt if not (set(range(x, y)) & PROT) and all(m.ok_v(v) and not m.plain_v(v) for v in range(x, y))]
                if gt and not any(v in used for x, y in gt for v in range(x, y)):
                    E.dele.update(v for x, y in gt for v in range(x, y)); used.update(v for x, y in gt for v in range(x, y))
                    E.add_before(gt[0][0], ('text', nc))
                    done(u, kind, 'שולב', ' '.join(V[x:y] for x, y in gt), nc, ctx_v(gt[0][0]), 'המילה שהעורך הוסיף כאן הוחלפה בנוסח ההגהה'); continue
            approx = False
            if not ok and nwords <= 3 and not force and next_m is not None and next_m == (nx[0] if nx else None) \
                    and (prev_m is None or prev_m != (ws[-1] if ws else None)):
                # a short addition whose word before was changed: before the next word, unless it is already there
                w2 = tb[al.p2b[next_m]][0]
                aw = ' ' + ' '.join(letters(w) for w in strip_codes(V[max(0, w2 - 30):w2 + 30]).split()) + ' '
                if m.ok_v(w2) and w2 not in used and (' ' + ' '.join(letters(w) for w in nc.split()) + ' ') not in aw:
                    E.add_before(w2, ('text', nc + ' ')); used.add(w2)
                    done(u, kind, 'שולב', '', nc, ctx_v(w2), 'מיקום משוער – לבדוק שההוספה במקום הנכון'); continue
            if not ok and nwords <= 3 and not force and prev_m is not None and prev_m == (ws[-1] if ws else None):
                v_ = tb[al.p2b[prev_m]][0] + len(tb[al.p2b[prev_m]][1])
                aw = ' ' + ' '.join(letters(w) for w in strip_codes(V[max(0, v_ - 30):v_ + 30]).split()) + ' '
                if (' ' + ' '.join(letters(w) for w in nc.split()) + ' ') in aw:
                    skip(u, kind, 'כבר כתוב בסמוך בקובץ הערוך'); continue
                ok = approx = True
            if not ok and (nwords >= 8 or force) and prev_m is not None and prev_m in ws[-6:]:
                ok = approx = True            # a long addition: after the nearest matching word, to be checked
            if not ok and next_m is not None and next_m == (nx[0] if nx else None) and (ws == [] or prev_m is None):
                v = tb[al.p2b[next_m]][0]      # at the very start: before the first word
                if m.ok_v(v) and v not in used:
                    E.add_before(v, ('text', nc + ' ')); used.add(v)
                    done(u, kind, 'שולב', '', nc, ctx_v(v)); continue
            if not ok:
                skip(u, kind, 'לא נמצא המקום בקובץ הערוך'); continue
            j = al.p2b[prev_m]; v = tb[j][0] + len(tb[j][1]) - 1
            if not m.ok_v(v) or v in used:
                # the word before was changed: put the addition before the next word instead
                w2 = tb[al.p2b[next_m]][0] if next_m is not None and al.p2b[next_m] > j else None
                if w2 is not None and w2 - v <= 40 and m.ok_v(w2) and w2 not in used:
                    E.add_before(w2, ('text', nc + ' ')); used.add(w2)
                    done(u, kind, 'שולב', '', nc, ctx_v(w2), 'מיקום משוער – לבדוק שההוספה במקום הנכון' if approx else ''); continue
                skip(u, kind, 'העורך שינה את המקום הזה'); continue
            E.add_after(v, ('text', ' ' + nc)); used.add(v)
            done(u, kind, 'שולב', '', nc, ctx_v(v + 1), 'מיקום משוער – לבדוק שההוספה במקום הנכון' if approx else ''); continue
        vs, why = v_span(os_, oe_)
        if vs is None:
            # maybe the editor marked this very correction as ($x) [$y]
            c = None
            ws = [w for w in al.words(max(0, os_ - 60), os_) if w in al.p2b]
            if ws:
                v0 = tb[al.p2b[ws[-1]]][0] + len(tb[al.p2b[ws[-1]]][1])
                c = in_con(v0, v0 + max(1, len(oc)) + 12)
            if c and letters(c[4]) == letters(nc):
                (s, e), _, (ys, ye), x, y = c
                dels = [v for v in range(s, e) if not (ys <= v < ye)]
                if all(m.ok_v(v) for v in dels) and not (set(dels) & used):
                    E.dele.update(dels); used.update(dels)
                    done(u, 'תיקון בסוגריים', 'שולב', V[s:e], y, ctx_v(s)); continue
            cur = now_text(os_, oe_)
            if cur is not None and letters(nc) and letters(strip_codes(cur)) == letters(nc):
                done(u, kind, 'כבר בקובץ', cur.strip(), nc, ctx_o(os_), 'העורך כבר כתב כמו ההגהה'); continue
            rng = now_range(os_, oe_) if not force else None
            if rng is not None and nc and not (set(range(*rng)) & used):
                # the files differ here without tracking (not the editor's work): where the editor's text is plain
                # and about the same length, the proofreader's word replaces it; the punctuation around it stays
                vl, vr = rng
                while vl < vr and not (V[vl].isalpha() or V[vl] in '\'"'): vl += 1
                while vr > vl and not V[vr - 1].isalpha() and V[vr - 1] not in '\'"': vr -= 1
                while vr > vl and V[vr - 1] in '\'"' and vr - 1 > vl and not V[vr - 2].isalpha(): vr -= 1
                seg = V[vl:vr]
                if (vl < vr and all(m.plain_v(v) for v in range(vl, vr)) and not re.search(r'[<>{}@\[\]()]', seg)
                        and not any(v in PROT for v in range(vl, vr))
                        and PM not in seg and len(seg.split()) == len(oc.split())
                        and not NAMES.search(seg) and not re.search(r'[,.:;]', seg)):
                    E.dele.update(range(vl, vr)); used.update(range(vl, vr))
                    E.add_before(vl, ('text', nc))
                    done(u, kind, 'שולב', seg, nc, ctx_v(vl), 'בקובץ הערוך היה נוסח אחר בלי מעקב – הוחלף בנוסח ההגהה'); continue
            if not force and nc and len(oc.split()) == 1 and len(nc.split()) == 1 and not NAMES.search(oc + ' ' + nc):
                # the editor replaced this very word in tracking (וגומר -> וכו') and the proofreader wrote another
                # (וג'): unless the editor's word fits the proofreader's, the proofreader's goes in – codes stay
                rng = now_range(os_, oe_)
                t = editor_swap(*rng, oc) if rng is not None else None
                if t is not None:
                    # the editor's expansion may run over several words (וז"ש -> וזה שאמר): if any stretch of his
                    # words around it reads as the proofreader's word, his wording stays
                    b0 = max(0, t[0] - 60)
                    ws_ = [(b0 + mm.start(), b0 + mm.end()) for mm in re.finditer(r"[\u05d0-\u05ea][\u05d0-\u05ea'\"\u05f3\u05f4]*", V[b0:t[1] + 60])]
                    k_ = next((i for i, w in enumerate(ws_) if w[0] == t[0]), None)
                    if k_ is not None:
                        for i0 in range(max(0, k_ - 3), k_ + 1):
                            for i1 in range(k_ + 1, min(len(ws_), k_ + 4) + 1):
                                if fits(' '.join(V[x:y] for x, y in ws_[i0:i1]), nc): t = None; break
                            if t is None: break
                if t is not None:
                    # the editor's tracked insertion holds more than this one word (ר"ש -> רבי שמעון): changing one
                    # of its words would break it – leave it for the report
                    own = {m.Vsrc[v][0] for v in range(*t) if m.Vsrc[v] is not None}
                    b0 = max(0, t[0] - 60)
                    near = [(b0 + mm.start(), b0 + mm.end()) for mm in re.finditer(r"[\u05d0-\u05ea][\u05d0-\u05ea'\"\u05f3\u05f4]*", V[b0:t[1] + 60])]
                    if any(w != t and not (set(range(*w)) & PROT) and any(m.Vsrc[v] is not None and m.Vsrc[v][0] in own for v in range(*w)) and not all(m.plain_v(v) for v in range(*w)) for w in near):
                        t = None
                if t is not None and not fits(V[t[0]:t[1]], nc) and not letters(V[t[0]:t[1]]).startswith(letters(nc)):
                    E.dele.update(range(*t)); used.update(range(*t))
                    E.add_before(t[0], ('text', nc))
                    done(u, kind, 'שולב', V[t[0]:t[1]], nc, ctx_v(t[0]), 'נוסח העורך לא מתאים למילה של המגיה – הועדף נוסח המגיה'); continue
            if force:
                rng = now_range(os_, oe_)
                if rng is not None and not (set(range(*rng)) & used):
                    vl, vr = rng
                    # marked in the report: only the editor's words change; his codes (<טק>, {אג..}, <ממ>(..)),
                    # paragraph marks and punctuation stay where they are
                    prot = set()
                    for mm in re.finditer(r'<[^<>]*>(?:\([^()]*\))?|\{[^{}]*\}', V[max(0, vl - 40):vr + 40]):
                        prot.update(range(max(0, vl - 40) + mm.start(), max(0, vl - 40) + mm.end()))
                    etoks = [(vl + mm.start(), vl + mm.end()) for mm in re.finditer(r"[\u05d0-\u05ea][\u05d0-\u05ea'\"\u05f3\u05f4]*", V[vl:vr])]
                    etoks = [(x, y) for x, y in etoks if not (set(range(x, y)) & prot) and PM not in V[x:y]]
                    nold = len(oc.split()) if oc else 0
                    if nold == 1 or (nold and not etoks):
                        # the word that stands for the proofreader's old word: the closest one in letters,
                        # preferring a word the editor changed in tracking
                        w0 = max(0, vl - 30)
                        near_ = [(w0 + mm.start(), w0 + mm.end()) for mm in re.finditer(r"[\u05d0-\u05ea][\u05d0-\u05ea'\"\u05f3\u05f4]*", V[w0:vr + 30])]
                        near_ = [(x, y) for x, y in near_ if not (set(range(x, y)) & PROT) and not (set(range(x, y)) & used)
                                 and PM not in V[x:y] and all(m.ok_v(v) for v in range(x, y))]
                        def deleted_by_editor(t):
                            # what the editor deleted right next to this word (his tracked replacement of it)
                            src = m.Vsrc[t[0]]
                            if src is None: return ''
                            ri = src[0]; got = []
                            for k in list(range(ri - 1, max(-1, ri - 4), -1)) + list(range(ri + 1, min(len(m.runs), ri + 4))):
                                if m.runs[k]['mode'] == 'D': got.append(''.join(m.runs[k]['chars']))
                            return ''.join(got)
                        def del_score(t):
                            # the editor's deletion next to this word that best matches the old word (closer is better)
                            src = m.Vsrc[t[0]]
                            if src is None or all(m.plain_v(v) for v in range(*t)): return 0
                            own = {m.Vsrc[v][0] for v in range(*t) if m.Vsrc[v] is not None}
                            best = 0
                            for step in (-1, 1):
                                ri = min(own) if step < 0 else max(own)
                                k = ri + step; acc = ''
                                while 0 <= k < len(m.runs) and abs(k - ri) <= 4:
                                    if m.runs[k]['mode'] == 'D':
                                        acc = (''.join(m.runs[k]['chars']) + acc) if step < 0 else (acc + ''.join(m.runs[k]['chars']))
                                        best = max(best, SequenceMatcher(None, letters(acc), letters(oc)).ratio() - 0.05 * abs(k - ri))
                                    elif k not in own and letters(strip_codes(''.join(m.runs[k]['chars']))): break
                                    k += step
                            return best
                        def sc_(t):
                            r_ = SequenceMatcher(None, letters(V[t[0]:t[1]]), letters(oc)).ratio()
                            rd = del_score(t)
                            dist = max(0, vl - t[1], t[0] - vr)
                            if vl <= t[0] < max(vr, vl + 1) and r_ >= 0.65: return 3 + r_     # the word itself is right here
                            if rd >= 0.6: return 0.6 + rd + 0.5 * r_ - 0.004 * dist
                            return r_ + (0.3 if vl <= t[0] < max(vr, vl + 1) else 0) - 0.004 * dist
                        best_ = max(near_, key=sc_, default=None)
                        etoks = [best_] if best_ and sc_(best_) >= 0.6 else ([] if not etoks else etoks)
                    etoks = etoks[:max(nold, 1)] if nold else []
                    dels = [v for x, y in etoks for v in range(x, y) if m.ok_v(v)]
                    if etoks: anchor = etoks[0][0]
                    else:
                        anchor = vl - 1
                        while anchor >= 0 and (anchor in prot or V[anchor].isspace()): anchor -= 1
                    if (dels or nc) and m.ok_v(anchor):
                        E.dele.update(dels); used.update(v for x, y in etoks for v in range(x, y))
                        if nc:
                            if etoks: E.add_before(anchor, ('text', nc))
                            else: E.add_after(anchor, ('text', ' ' + nc)); used.add(anchor)
                        was = ' '.join(V[x:y] for x, y in etoks)
                        done(u, kind, 'שולב', was, nc or '(נמחק)', ctx_v(vl), 'הנוסח של העורך הוחלף בנוסח ההגהה'); continue
            rng = now_range(os_, oe_) if not force else None
            if rng is not None and nc and not (set(range(*rng)) & used):
                # the files differ here without tracking (not the editor's work): where the editor's text is plain
                # and about the same length, the proofreader's word replaces it; the punctuation around it stays
                vl, vr = rng
                while vl < vr and not (V[vl].isalpha() or V[vl] in '\'"'): vl += 1
                while vr > vl and not V[vr - 1].isalpha() and V[vr - 1] not in '\'"': vr -= 1
                while vr > vl and V[vr - 1] in '\'"' and vr - 1 > vl and not V[vr - 2].isalpha(): vr -= 1
                seg = V[vl:vr]
                if (vl < vr and all(m.plain_v(v) for v in range(vl, vr)) and not re.search(r'[<>{}@\[\]()]', seg)
                        and not any(v in PROT for v in range(vl, vr))
                        and PM not in seg and len(seg.split()) == len(oc.split())
                        and not NAMES.search(seg) and not re.search(r'[,.:;]', seg)):
                    E.dele.update(range(vl, vr)); used.update(range(vl, vr))
                    E.add_before(vl, ('text', nc))
                    done(u, kind, 'שולב', seg, nc, ctx_v(vl), 'בקובץ הערוך היה נוסח אחר בלי מעקב – הוחלף בנוסח ההגהה'); continue
            if force:
                rng = now_range(os_, oe_)
                if rng is not None and not (set(range(*rng)) & used):
                    vl, vr = rng
                    while vl < vr and V[vl].isspace(): vl += 1
                    while vr > vl and V[vr - 1].isspace(): vr -= 1
                    dels = [v for v in range(vl, vr) if m.ok_v(v)]
                    anchor = dels[0] if dels else (vl - 1 if m.ok_v(vl - 1) else None)
                    if anchor is not None:
                        E.dele.update(dels); used.update(range(vl, vr))
                        if nc:
                            if dels: E.add_before(anchor, ('text', nc))
                            else: E.add_after(anchor, ('text', ' ' + nc))
                        done(u, kind, 'שולב', V[vl:vr], nc or '(נמחק)', ctx_v(vl), 'הנוסח של העורך הוחלף בנוסח ההגהה'); continue
            rng = now_range(os_, oe_) if not force else None
            if rng is not None and nc and not (set(range(*rng)) & used):
                vl, vr = rng
                while vl < vr and not (V[vl].isalpha() or V[vl] in '\'"'): vl += 1
                while vr > vl and not V[vr - 1].isalpha() and V[vr - 1] not in '\'"': vr -= 1
                while vr > vl and V[vr - 1] in '\'"' and vr - 1 > vl and not V[vr - 2].isalpha(): vr -= 1
                seg = V[vl:vr]
                if vl < vr and not all(m.plain_v(v) for v in range(vl, vr)):
                    if fits(seg, nc) or fits_around(vl, vr, nc):
                        skip(u, 'נוסח העורך מתאים', 'נוסח העורך (פתיחת ר"ת / כתיב) מתאים למילה של המגיה – נשאר כמו אצל העורך', seg); continue
                    nseg, nn = len([w for w in seg.split() if letters(w)]), len(nc.split())
                    lo_ = letters(strip_codes(seg)); lold = letters(oc)
                    near = bool(lold) and (SequenceMatcher(None, lo_, lold).ratio() >= 0.5 or fits(seg, oc) or fits(oc, seg))
                    if (near and V[vl - 1:vl] not in ('>', '}') and V[vr:vr + 1] not in ('<', '{')
                            and not re.search(r'[<>{}@\[\]()]', seg) and PM not in seg and not NAMES.search(seg)
                            and not re.search(r'[,.:;]', seg) and nseg <= max(3, 2 * nn) and nn <= max(3, 2 * nseg)):
                        dels = [v for v in range(vl, vr) if m.ok_v(v)]
                        anchor = dels[0] if dels else None
                        if anchor is not None:
                            E.dele.update(dels); used.update(range(vl, vr))
                            E.add_before(anchor, ('text', nc))
                            done(u, kind, 'שולב', seg, nc, ctx_v(vl), 'נוסח העורך לא מתאים למילה של המגיה – הועדף נוסח המגיה'); continue
            rng2 = now_range(os_, oe_)
            if rng2 is not None and why == 'בקובץ הערוך נוסח שונה במקום הזה' and not all(m.plain_v(v) for v in range(*rng2)):
                why = 'העורך שינה את המקום הזה במעקב'
            skip(u, kind, why, (cur or '').strip()[:120]); continue
        if set(vs) & used:
            skip(u, kind, 'חופף לתיקון אחר'); continue
        c = in_con(vs[0], vs[-1] + 1)
        if c and not force:
            (s, e), _, (ys, ye), x, y = c
            if letters(y) == letters(nc):
                dels = [v for v in range(s, e) if not (ys <= v < ye)]
                if all(m.ok_v(v) for v in dels) and not (set(dels) & used):
                    E.dele.update(dels); used.update(dels)
                    done(u, 'תיקון בסוגריים', 'שולב', V[s:e], y, ctx_v(s)); continue
            skip(u, kind, 'העורך סימן במקום הזה תיקון אחר', V[s:e]); continue
        # where the editor changed nothing, the proofread wording goes in as it is (spelling and abbreviations too);
        # where he did change something, his spelling and his expansions of abbreviations stay
        touched = not all(m.plain_v(v) for v in vs)
        if touched and not force and nc and (fits(V[vs[0]:vs[-1] + 1], nc) or fits_around(vs[0], vs[-1] + 1, nc)):
            skip(u, 'נוסח העורך מתאים', 'נוסח העורך (פתיחת ר"ת / כתיב) מתאים למילה של המגיה – נשאר כמו אצל העורך', V[vs[0]:vs[-1] + 1]); continue
        vs = [v for v in vs if v not in PROT] or vs
        if any(v in PROT for v in vs):
            skip(u, kind, 'קוד של העורך במקום הזה'); continue
        E.dele.update(vs); used.update(vs)
        if nc: E.add_before(vs[0], ('text', nc))
        done(u, kind, 'שולב', V[vs[0]:vs[-1] + 1], nc or '(נמחק)', ctx_v(vs[0]))

    # --- comments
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
    def note(v1, v2, text):
        c = etree.Element(q('comment')); c.set(q('author'), author); c.set(q('date'), date); c.set(q('initials'), author[:1])
        pp = etree.SubElement(c, q('p')); r0 = etree.SubElement(pp, q('r')); t0 = etree.SubElement(r0, q('t')); t0.text = text
        anchor_comment(v1, v2, c)

    missed = 0
    for cid, (s, e) in sorted(anch.items(), key=lambda x: x[1][0] or 0):
        if s is None or cid not in pcom: continue
        if e is None: e = s + 1
        os_, oe_ = opos[min(s, len(atoms))], opos[min(max(s, e - 1), len(atoms))]
        v1 = al.p_to_v(os_, +1); v2 = al.p_to_v(max(os_, oe_), -1)
        if v1 is None: v1 = v2
        if v2 is None: v2 = v1
        if v1 is None: missed += 1; continue
        if v2 < v1: v2 = v1
        anchor_comment(v1, v2, copy.deepcopy(pcom[cid]))
        log.append(('הערת מגיה', V[v1:v2 + 1][:60].replace(PM, ' / '), ctext.get(cid, ''), ''))

    # --- moved passages: leave the text where it is, add a note saying where the proofreader moved it
    for ud, ui, ratio in moves:
        lead = len(ud['old']) - len(ud['old'].lstrip()); os_ = ud['os'] + lead; oe_ = os_ + len(ud['old'].strip())
        va = al.p_to_v(os_, +1); vb = al.p_to_v(max(os_, oe_ - 1), -1)
        vd = al.p_to_v(max(0, ui['os'] - 1), -1)
        if va is None or vb is None or vd is None:
            skip(ud, 'קטע שהועבר', 'לא נמצא המקום בקובץ הערוך'); continue
        while vd + 1 < len(V) and not V[vd + 1].isspace() and V[vd + 1] != PM and m.ok_v(vd + 1): vd += 1
        words = strip_codes(V[max(0, vd - 200):vd + 1]).split()[-6:]
        text = 'בהגהה קטע זה הועבר למקום אחר: אחרי המילים "%s"' % ' '.join(words)
        if ratio < 0.98: text += '. בנוסח שבמקום החדש יש גם תיקונים – יש להשוות.'
        note(va, max(va, vb), text)
        log.append(('קטע שהועבר', V[va:va + 60].replace(PM, ' / '), text, ''))

    nprf = sum(1 for r in log if r[0] not in ('הערת מגיה', 'קטע שהועבר'))
    write_output(files, infos, mroot, croot, m, E, author, date, out_path, log, missed,
                 mode_note='\n(בקובץ המוגה נמצאו %d תיקוני מגיה במעקב אחר שינויים, וכל אחד מהם נבדק)' % nprf)


def merge(model_path, proof_path, out_path, author, ignore_authors=DEFAULT_IGNORE, marks_path=None):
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
    proot = etree.fromstring(pdoc)
    pcom = {}
    if pcom_xml is not None:
        pcom = {x.get(q('id')): x for x in etree.fromstring(pcom_xml).iter(q('comment'))}
    ctext = {k: ''.join(x.itertext()).strip() for k, x in pcom.items()}

    # the proofreader's corrections as tracked changes? then apply each one directly
    ignore = tuple(x for x in (ignore_authors or ()) if x)
    def is_proof(a): return bool(a) and a != author and not any(x in a for x in ignore)
    atoms, anch_atoms = read_proof_atoms(proot)
    n_tracked = sum(1 for c, k, a in atoms if k in 'ID' and is_proof(a) and c != PM)
    if n_tracked >= 5:
        say('בקובץ המוגה יש תיקוני מגיה במעקב אחר שינויים – כל תיקון ייבדק וישולב בנפרד.')
        forced = read_marks(marks_path) if marks_path else set()
        if forced: say('תיקונים שסומנו בדוח להוספה: %d' % len(forced))
        return merge_tracked(files, infos, mroot, m, atoms, anch_atoms, pcom, ctext, out_path, author, date, is_proof, forced)
    if marks_path:
        say('שים לב: סימון תיקונים בדוח עובד רק כשבקובץ המוגה התיקונים מסומנים במעקב אחר שינויים.')

    P, anch = read_proof(proot)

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
    def nm(kind, model_txt, proof_txt, pos, reason):
        log.append((kind, 'לא שולב', model_txt, proof_txt, P[max(0, pos - 35):pos].replace(PM, ' / '), reason, ''))
    for tag, i1, i2, j1, j2 in ops:
        if tag != 'replace': continue
        pw = [t for _, t in tp[i1:i2] if t.strip()]; bwd = [(s, t) for s, t in tb[j1:j2] if t.strip()]
        if not pw or len(pw) != len(bwd): continue
        if not all(HEB_WORDS.match(t) for t in pw) or not all(HEB_WORDS.match(t) for _, t in bwd): continue
        for pword, (bpos, bword) in zip(pw, bwd):
            lp, lb = letters(pword), letters(bword)
            if lp == lb or not lp or not lb: continue
            if abs(len(lp) - len(lb)) > 1 and (QUOTE.search(pword) or QUOTE.search(bword)): continue   # abbreviation expansions
            if re.search(r"['׳]$", pword) and lb.startswith(lp): continue
            if ('"' in pword) != ('"' in bword): continue
            if nzl_skip(tp[i1][0], lb): continue
            if lp in SKIPW or lb in SKIPW: continue                                   # headings (דף/שיטה/שורה)
            if NAMES.search(pword) or NAMES.search(bword):
                nm('שמות קודש', bword, pword, tp[i1][0], 'העורך כותב שמות קודש בנוסח אחיד'); continue
            if spelling_only(pword, bword):
                nm('כתיב מלא / חסר', bword, pword, tp[i1][0], 'הבדל כתיב (ו/י) – הכלי משאיר את כתיב העורך'); continue
            if 'אלק' in lp and lp.replace('ק', 'ה') == lb: continue
            one_letter = 2 <= len(lp) == len(lb) <= 3 and sum(x_ != y_ for x_, y_ in zip(lp, lb)) == 1
            if not one_letter and SequenceMatcher(None, lp, lb).ratio() < 0.6:
                nm('החלפת מילה', bword, pword, tp[i1][0], 'המילים שונות מדי – ייתכן שאינן מקבילות, לבדוק'); continue
            b1, b2 = bpos, bpos + len(bword)
            if bword.startswith("'") and not pword.startswith("'"): b1 += 1
            if bword.endswith("'") and not pword.endswith("'") and not re.search(r"['׳]$", pword): b2 -= 1
            vs = vis_range(b1, b2)
            if vs is None:
                nm('החלפת מילה', bword, pword, tp[i1][0], 'העורך מחק או שינה את המקום הזה'); continue
            if in_con(vs[0], vs[-1] + 1): continue
            E.dele.update(vs); E.add_before(vs[0], ('text', pword))
            log.append(('החלפת מילה', B[b1:b2], pword, ctx(vs[0])))

    # --- 3. words added / missing (long additions of the proofreader included)
    for tag, i1, i2, j1, j2 in ops:
        if tag == 'delete':                       # in proof only -> add
            words = [t for _, t in tp[i1:i2] if t.strip()]
            text = ''.join(t for _, t in tp[i1:i2])
            heb = [w_ for w_ in words if letters(w_)]
            if not heb or any(w_ in SKIPW for w_ in words): continue
            if len(heb) <= 3 and not all(PLAIN.match(w_) for w_ in words): continue
            if j1 == 0 or j1 >= len(tb): continue
            ps_, pe_ = tp[i1][0], tp[i2 - 1][0] + len(tp[i2 - 1][1])
            if re.search(r'[@\u00b6{}<>]', P[max(0, ps_ - 3):pe_ + 3]):
                if len(heb) > 3: nm('הוספה ארוכה', '', text.strip()[:300], ps_, 'ההוספה כוללת מעבר פסקה או קוד – לא שולבה, לבדוק')
                continue
            if len(heb) > 3 and len(letters(text)) >= 60 and locate(ps_, pe_) is not None: continue   # a copy of text found elsewhere (moved)
            bprev = tb[j1 - 1]; bpos = bprev[0] + len(bprev[1]) - 1
            v = m.Bv[bpos] if bpos < len(m.Bv) else None
            if v is None or not m.plain_v(v):
                if len(heb) > 3: nm('הוספה ארוכה', '', text.strip()[:300], ps_, 'לא נמצא המקום בקובץ הערוך')
                continue
            if not text.startswith(' ') and V[v] != ' ': text = ' ' + text.lstrip()
            if text.endswith(' ') and V[v + 1:v + 2] == ' ': text = text.rstrip()
            E.add_after(v, ('text', text))
            log.append(('הוספה ארוכה' if len(heb) > 3 else 'הוספת מילה', '', text.strip(), ctx(v + 1)))
        elif tag == 'insert':                     # in model only -> delete
            words = [t for _, t in tb[j1:j2] if t.strip()]
            if not (1 <= len(words) <= 3) or not all(PLAIN.match(w_) for w_ in words) or any(w_ in SKIPW for w_ in words): continue
            b1 = tb[j1][0]; b2 = tb[j2 - 1][0] + len(tb[j2 - 1][1])
            if re.search(r'[\u00b6(){}<>\[\]$]', B[max(0, b1 - 3):b2 + 3]): continue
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
    write_output(files, infos, mroot, croot, m, E, author, date, out_path, log, missed)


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
    ap.add_argument('--marks', help='דוח מסומן (csv או xlsx): התיקונים שסומנו בעמודה "להוסיף" יתווספו')
    ap.add_argument('--ignore-authors', default=','.join(DEFAULT_IGNORE),
                    help='שמות כותבים (מופרדים בפסיק) שהשינויים שלהם בקובץ המוגה אינם הגהה, למשל עריכת מחשב')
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
            from tkinter import messagebox
            if not a.marks and messagebox.askyesno('שילוב הגהה', 'יש לך דוח מסומן (עמודה "להוסיף") מהרצה קודמת על אותם קבצים?\n\nאם לא – לחץ "לא".', parent=root):
                a.marks = filedialog.askopenfilename(parent=root, title='3. בחר את הדוח המסומן', initialdir=os.path.dirname(a.model),
                                                     filetypes=[('דוח', '*.csv *.xlsx')]) or None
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
        merge(a.model, a.proof, out, a.author, tuple(x.strip() for x in a.ignore_authors.split(',')), a.marks)
    except HagahaError as e:
        fail(str(e))
    except PermissionError:
        fail('לא ניתן לכתוב את %s. אולי הוא פתוח ב-Word? סגור אותו ונסה שוב.' % out)


if __name__ == '__main__':
    main()
