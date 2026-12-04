"""Denetim sonucunu (Auditor) arayüzün göstereceği kayıtlara dönüştürür."""
import html
from collections import defaultdict
from dataclasses import dataclass, field
from ..rules import LEVELS, LEVEL_TR
from ..common import search_fold

E = html.escape


@dataclass
class Item:
    group: str            # 'Dipnotlar' | 'Gövde' | 'Kaynakça' | 'Excel' | 'Dosyalar' | 'Genel'
    title: str
    kind: str             # 'dipnot' | 'govde' | 'kaynakca' | 'excel' | 'dosya' | 'genel'
    ref: object
    findings: list = field(default_factory=list)   # etkin bulgular (kaldırılanlar hariç)
    search: str = ''
    sources: list = field(default_factory=list)   # [(Source, loc)]
    all_findings: list = None                      # kaldırılanlar dahil hepsi
    dismissed: list = field(default_factory=list)  # 'Bulguyu kaldır' ile kaldırılanlar
    label: str = ''                                # listede görünen ad (boşsa title); title kimliğe girer, değiştirilmez

    def __post_init__(self):
        if self.all_findings is None:
            self.all_findings = list(self.findings)

    def related_rows(self):
        """Excel bulgusunun ilgilendirdiği hücreler [(satır, sütun)], satır sırasıyla, tekrarsız."""
        cells = []
        for f in self.findings or self.all_findings:
            for c in f.rows or []:
                if c not in cells:
                    cells.append(c)
        return sorted(cells)

    def related_footnotes(self):
        """Etkin bulgularının ilgilendirdiği bütün dipnot numaraları (ör. birleştirme, kısa dipnot tutarlılığı)."""
        nums = {n for f in self.findings if isinstance(f.ref, list) for n in f.ref if isinstance(n, int)}
        if nums and self.kind == 'dipnot':
            nums.add(self.ref)
        return sorted(nums)

    @property
    def level(self):
        if not self.findings:
            return 'ok'
        return min(self.findings, key=lambda f: LEVELS[f.level]).level

    @property
    def cats(self):
        return {f.cat for f in self.findings}


G_FN, G_BODY, G_WBIB, G_NEWBIB, G_EXCEL, G_FILES, G_GEN = (
    'Dipnotlar', 'Gövde metni', 'Tezdeki kaynakça (Word)', 'Yeni kaynakça (Excel’den üretilen)',
    'Bilgiler Listesi (Excel)', 'Kaynak dosyaları', 'Genel')
GROUP_ORDER = [G_FN, G_BODY, G_WBIB, G_NEWBIB, G_EXCEL, G_FILES, G_GEN]


def build_items(A):
    from ..places import _short
    items = []
    by_fn = defaultdict(list)
    by_body = defaultdict(list)
    by_wbib = defaultdict(list)     # tezin KAYNAKÇA bölümündeki girdi sırası -> bulgular
    missing = []                    # atıf yapılıp tezdeki kaynakçada bulunmayan kaynaklar
    general = []
    for f in A.findings:
        if f.where == 'kaynakca' and isinstance(f.ref, int):
            by_wbib[f.ref].append(f)
        elif f.where == 'genel' and f.cat == 'Kaynakça':
            missing.append(f)
        elif f.where == 'dipnot':
            by_fn[f.ref].append(f)
        elif f.where == 'govde' and f.cat == 'Dipnot konumu' and isinstance(f.ref, int):
            by_fn[f.ref].append(f)      # ref dipnot numarasıdır: o dipnotun kaydında, Word'de göster ile yerine gidilir
        elif f.where == 'govde' and isinstance(f.ref, int):
            by_body[f.ref].append(f)
        elif f.where == 'govde' and isinstance(f.ref, list):
            for n in f.ref:
                by_fn[n].append(f)
        elif f.where == 'genel' and isinstance(f.ref, list):
            for n in f.ref:
                by_fn[n].append(f)
        else:
            general.append(f)
    for fn in A.doc.footnotes:
        cits = A.fn_cits.get(fn.num, [])
        it = Item(G_FN, f'Dipnot {fn.num}', 'dipnot', fn.num, by_fn.get(fn.num, []),
                  search_fold(fn.rt.text), [(c.source, c.loc, c.form) for c in cits])
        items.append(it)
    for i, fs in sorted(by_body.items()):
        p = A.doc.body[i]
        items.append(Item(G_BODY, f'Paragraf {i + 1}', 'govde', i, fs, search_fold(p.rt.text),
                          label=f'Paragraf: “{_short(p.rt.text, 45)}”'))
    # tezin KAYNAKÇA bölümü: her girdi ayrı kayıt, girdinin kendi metniyle
    for i, fs in sorted(by_wbib.items()):
        b = A.doc.bib[i]
        s = A.bib_match.get(i)
        items.append(Item(G_WBIB, f'Girdi {i + 1}', 'wbib', i, fs, search_fold(b.rt.text),
                          [(s, '', 'kay')] if s is not None else [],
                          label=f'{i + 1}. girdi: {_short(b.rt.text, 55)}'))
    for f in missing:
        items.append(Item(G_WBIB, f.msg[:60], 'eksik', f, [f], search_fold(f.msg),
                          label=f'EKSİK: {_short(f.fix.text if f.fix is not None else f.msg, 55)}'))
    for b in A.word_only:
        f0 = A.word_only_findings[id(b)]
        items.append(Item(G_WBIB, '(eski) ' + b.rt.text[:62], 'eski', b, [f0], search_fold(b.rt.text),
                          label=f'Excel’de yok: {_short(b.rt.text, 50)}'))
    for g in general:
        items.append(Item(G_GEN, g.msg[:60], 'genel', g, [g], search_fold(g.msg)))
    # yeni kaynakça bulguları denetimde bir kez üretilir; rapor da aynı nesneleri kullanır (kaldırma ikisinde de geçerli)
    for e in A.bibliography:
        items.append(Item(G_NEWBIB, e.new.text[:70], 'kaynakca', e, list(e.findings), search_fold(e.new.text),
                          [(e.source, '', 'kay')]))
    for f in A.excel_findings:
        cells = f.rows or ([(f.ref, None)] if isinstance(f.ref, int) else [])
        where = (f'{cells[0][0]}. satır' if len(cells) == 1 else f'{len(cells)} satır' if cells else 'liste geneli')
        items.append(Item(G_EXCEL, f.msg[:70], 'excel', f, [f], search_fold(f.msg + ' ' + (f.detail or '')),
                          label=f'[{where}] {f.msg[:70]}'))
    for f in getattr(A, 'file_findings', []):
        src = next((s for s in A.sources if s.sid == f.ref), None)
        items.append(Item(G_FILES, f.msg[:70], 'dosya', f, [f], search_fold(f.msg), [(src, '', 'kay')] if src else []))
    return items


# ------------------------------------------------------------------ ayrıntı HTML

CSS = ''


def set_colors(c):
    """Temaya göre ayrıntı panelinin stilini kurar (themes.colors_for çıktısı)."""
    global CSS
    CSS = f'''
<style>
body{{font-family:"Segoe UI",sans-serif;font-size:10pt;color:{c['text']}}}
h3{{color:{c['text']}}}
.cite{{font-family:"Times New Roman",serif;font-size:13pt;line-height:150%}}
.now{{background:{c['now']};padding:6px}}
.fix{{background:{c['fix']};padding:6px}}
.lbl{{font-size:8pt;color:{c['mute']};font-weight:bold;letter-spacing:1px}}
.h{{background:{c['h']}}}.u{{background:{c['u']}}}.o{{background:{c['o']}}}
.lv-hata{{color:{c['hata']};font-weight:bold}}.lv-uyari{{color:{c['uyari']};font-weight:bold}}.lv-oneri{{color:{c['oneri']};font-weight:bold}}.lv-bilgi{{color:{c['bilgi']};font-weight:bold}}
.cat{{color:{c['mute']}}}
.ctx{{font-family:"Times New Roman",serif;font-size:12pt}}
.ref{{color:{c['ref']};font-weight:bold}}
.d-del{{background:{c['dele']};text-decoration:line-through}}.d-ins{{background:{c['ins']}}}
.mono{{font-family:Consolas,monospace;font-size:9pt;color:{c['mute']}}}
.legend{{font-size:8pt;color:{c['mute']}}}
a{{color:{c['ref']}}}
.act{{font-size:8pt}}
.gone{{color:{c['mute']}}}
.yer{{color:{c['ref']};font-size:9pt}}
</style>'''


set_colors(dict(text='#1f1d1a', mute='#6b665e', now='#f4f1ea', fix='#eaf4ea', h='#f9c9c3', u='#ffe0a3', o='#cfe2f3',
                ref='#7a3b1d', hata='#b42318', uyari='#a15c00', oneri='#2f5f8a', bilgi='#5b5f66', dele='#f9c9c3', ins='#cfe2f3'))


def _marks(findings):
    out = []
    cls = {'hata': 'h', 'uyari': 'u', 'oneri': 'o'}
    for f in findings:
        if f.level in cls:
            for a, b in f.spans:
                out.append((a, b, cls[f.level]))
    out.sort(key=lambda x: {'o': 0, 'u': 1, 'h': 2}[x[2]])
    return out


def _fn_links(f, current=None):
    """Birden çok dipnotu ilgilendiren bulguda her dipnota tıklanabilir bağlantı."""
    if not isinstance(f.ref, list) or len(f.ref) < 2:
        return ''
    links = ' · '.join(f'<b>{n}</b>' if n == current else f'<a href="fn:{n}">{n}</a>' for n in f.ref)
    return f'<br><span class="cat">İlgili dipnotlar: {links}</span>'


def _row_links(f):
    """Birden çok Excel hücresini ilgilendiren bulguda her hücreye (Excel'de) tıklanabilir bağlantı."""
    cells = f.rows or []
    if len(cells) < 2:
        return ''
    links = ' · '.join(f'<a href="row:{r}:{c}">{c}{r}</a>' for r, c in cells[:200])
    more = f' … (+{len(cells) - 200})' if len(cells) > 200 else ''
    return f'<br><span class="cat">Excel hücreleri (tıklayınca Excel’de açılır): {links}{more}</span>'


def _flist(findings, item=None, action=None, A=None):
    """action: 'dismiss' → her bulguya 'kaldır', 'undo' → 'geri al' bağlantısı (item.all_findings sırasıyla).
    A verilirse her bulgunun altında YER satırı (hata tezin / Excel'in neresinde) gösterilir."""
    from ..places import place
    rows = []
    seen = {}
    for f in sorted(findings, key=lambda f: LEVELS[f.level]):
        k = (f.level, f.cat, f.msg)
        seen[k] = seen.get(k, 0) + 1
    done = set()
    current = item.ref if item is not None and item.kind == 'dipnot' else None
    for f in sorted(findings, key=lambda f: LEVELS[f.level]):
        k = (f.level, f.cat, f.msg)
        if k in done:
            continue
        done.add(k)
        n = seen[k]
        det = f'<br><span class="cat">{f.detail}</span>' if f.detail else ''
        act = ''
        if action and item is not None:
            i = next(j for j, x in enumerate(item.all_findings) if x is f)
            act = (f' &nbsp;<a href="dismiss:{i}" class="act">[kaldır]</a>' if action == 'dismiss'
                   else f' &nbsp;<a href="undo:{i}" class="act">[geri al]</a>')
        yer = place(A, f) if A is not None else ''
        yer = f'<br><span class="yer">Yer: {E(yer)}</span>' if yer else ''
        rows.append(f'<p><span class="lv-{f.level}">{LEVEL_TR[f.level].upper()}</span> '
                    f'<span class="cat">{E(f.cat)}</span> — {E(f.msg)}{" ×" + str(n) if n > 1 else ""}{act}'
                    f'{yer}{_fn_links(f, current)}{_row_links(f)}{det}</p>')
    return ''.join(rows)


def _findings_html(item, A, empty=''):
    """Etkin bulgular ('kaldır' bağlantılı) + kaldırılan bulgular ('geri al' bağlantılı)."""
    out = _flist(item.findings, item, 'dismiss', A) or empty
    if item.dismissed:
        out += ('<p class="lbl">KALDIRILAN BULGULAR (hata değil diye işaretlendi)</p>'
                f'<div class="gone">{_flist(item.dismissed, item, "undo", A)}</div>')
    return out


def _rt_html(rt, marks=None):
    h = rt.to_html(marks or [])
    return h.replace('<mark class="h">', '<span class="h">').replace('<mark class="u">', '<span class="u">') \
            .replace('<mark class="o">', '<span class="o">').replace('</mark>', '</span>')


def detail(A, item, skip=()):
    """(html, düzeltilmiş RText ya da None, stil anahtarı). skip: uygulanmayacak düzeltmeler (kaldırılan bulgular)."""
    fixed = None
    style = 'dipnot'
    parts = [CSS]
    from . import model as _m
    parts[0] = _m.CSS
    if item.kind == 'dipnot':
        fn = A.doc.footnotes[item.ref - 1]
        parts.append(f'<h3>Dipnot {fn.num} <span class="cat">{E(fn.heading)}</span></h3>')
        parts.append(f'<p class="lbl">TEZDEKİ HÂLİ</p><div class="cite now">{_rt_html(fn.rt, _marks(item.findings))}</div>')
        if A.fn_ops.get(fn.num):
            fixed = A.fixed_footnote(fn.num, skip)
            if fixed.text != fn.rt.text or fixed.ital != fn.rt.ital:
                parts.append(f'<p class="lbl">OLMASI GEREKEN</p><div class="cite fix">{_rt_html(fixed)}</div>')
            else:
                fixed = None
        parts.append(_findings_html(item, A, '<p>Bu dipnotta bulgu yok.</p>'))
        # gövde bağlamı
        if fn.para >= 0:
            p = A.doc.body[fn.para]
            t = p.rt.text
            k = t.rfind('. ', 0, fn.pos - 260) if fn.pos > 260 else -1
            a = k + 2 if k >= 0 else 0
            b = t.find('. ', fn.pos + 1)
            b = len(t) if b < 0 else min(len(t), b + 1)
            ctx = E(t[a:fn.pos]) + f'<span class="ref"><sup>▲{fn.num}</sup></span>' + E(t[fn.pos:b])
            parts.append(f'<p class="lbl">METİNDEKİ BAĞLAMI</p><p class="ctx">{"…" if a else ""}{ctx}{"…" if b < len(t) else ""}</p>'
                         f'<p class="legend">▲ işareti dipnotun metindeki yerini gösterir; hata vurgusu değildir.</p>')
        for s, loc, form in item.sources:
            first = A.src_first.get(s.sid)
            parts.append(f'<p class="mono">{s.sid} · {s.tip} · {"tam" if form == "tam" else "kısa"} · {E(loc)} · '
                         f'tezde ilk {first}. dipnot · dosya: {E(s.dosya or "—")}</p>')
    elif item.kind == 'govde':
        p = A.doc.body[item.ref]
        style = 'govde'
        parts.append(f'<h3>Tezin gövde metni <span class="cat">{E(p.heading)}</span></h3>')
        parts.append(f'<p class="lbl">TEZDEKİ HÂLİ</p><div class="cite now">{_rt_html(p.rt, _marks(item.findings))}</div>')
        if A.body_ops.get(item.ref):
            fixed = A.fixed_body(item.ref, skip)
            if fixed.text != p.rt.text or fixed.ital != p.rt.ital:
                parts.append(f'<p class="lbl">OLMASI GEREKEN</p><div class="cite fix">{_rt_html(fixed)}</div>')
            else:
                fixed = None
        parts.append(_findings_html(item, A))
    elif item.kind == 'wbib':
        # tezin KAYNAKÇA bölümündeki bir girdi
        i = item.ref
        b = A.doc.bib[i]
        style = 'kaynakca'
        parts.append(f'<h3>Tezin KAYNAKÇA bölümü · {i + 1}. girdi</h3>')
        parts.append(f'<p class="lbl">TEZDEKİ KAYNAKÇADA YAZILAN</p><div class="cite now">{_rt_html(b.rt, _marks(item.findings))}</div>')
        if A.bib_ops.get(i):
            fixed = A.fixed_bib(i, skip)
            if fixed.text != b.rt.text or fixed.ital != b.rt.ital:
                parts.append(f'<p class="lbl">OLMASI GEREKEN</p><div class="cite fix">{_rt_html(fixed)}</div>')
            else:
                fixed = None
        s = A.bib_match.get(i)
        if s is not None:
            parts.append(f'<p class="mono">Bilgiler Listesi’ndeki karşılığı: {s.sid} · KAYNAKÇA (D) sütunu · '
                         f'tezde ilk {A.src_first.get(s.sid)}. dipnotta</p>')
        else:
            parts.append('<p class="mono">Bu girdinin Bilgiler Listesi’nde (Excel) karşılığı bulunamadı.</p>')
        parts.append(_findings_html(item, A))
    elif item.kind == 'eksik':
        f = item.all_findings[0]
        style = 'kaynakca'
        parts.append('<h3>Tezin KAYNAKÇA bölümünde eksik girdi</h3>')
        if f.fix is not None:
            fixed = f.fix
            parts.append(f'<p class="lbl">KAYNAKÇAYA EKLENECEK GİRDİ (Bilgiler Listesi’nden)</p>'
                         f'<div class="cite fix">{_rt_html(f.fix)}</div>')
        parts.append(_findings_html(item, A))
    elif item.kind == 'kaynakca':
        e = item.ref
        style = 'kaynakca'
        parts.append(f'<h3>Excel’den üretilen yeni kaynakça · {e.source.sid} <span class="cat">Excel {e.first_num}. dipnot</span></h3>')
        parts.append('<p class="legend">Bu kayıt tezdeki kaynakçayı değil, Bilgiler Listesi’nin KAYNAKÇA sütunundan yeniden '
                     'üretilen kaynakçayı (Dışa aktar › Word: yeni kaynakça) anlatır.</p>')
        parts.append(f'<p class="lbl">EXCEL’DEKİ HÂLİ</p><div class="cite now">{_rt_html(e.old)}</div>')
        parts.append(f'<p class="lbl">YENİ KAYNAKÇADAKİ HÂLİ</p><div class="cite fix">{_rt_html(e.new)}</div>')
        fixed = e.new
        parts.append(_findings_html(item, A))
    elif item.kind == 'eski':
        style = 'kaynakca'
        parts.append('<h3>Tezin KAYNAKÇA bölümü · Bilgiler Listesi’nde karşılığı olmayan girdi</h3>')
        parts.append(f'<div class="cite now">{_rt_html(item.ref.rt)}</div>')
        parts.append(_findings_html(item, A))
    else:
        parts.append(f'<h3>{E(item.group)}</h3>')
        parts.append(_findings_html(item, A))
    return ''.join(parts), fixed, style
