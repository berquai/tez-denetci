"""Kaynak klasörü denetimi: köprü çözümleme, kırık köprü, atıfsız dosya, sayfa kayması tahmini."""
import os
import re
from urllib.parse import unquote
from rapidfuzz import fuzz, process
from .common import norm
from .rules import Finding

EXTS = ('.pdf', '.docx', '.doc', '.xlsx', '.xls', '.epub', '.jpg', '.jpeg', '.png', '.tif', '.tiff', '.txt', '.htm', '.html')


def link_kind(link):
    """'web' (http, mailto…), 'ic' (çalışma kitabı içi '#Sayfa1!A1'), 'formul' (=HYPERLINK değeri okunamadı), 'dosya'."""
    l = (link or '').strip()
    if l == '?':
        return 'formul'
    if l.startswith('#'):
        return 'ic'
    if re.match(r'^(https?|mailto|ftp):', l, re.I) or l.lower().startswith('www.'):
        return 'web'
    return 'dosya'


def link_paths(link):
    """Köprü metninden denenecek dosya yolları (en olası önce)."""
    l = (link or '').strip()
    if not l or link_kind(l) != 'dosya':
        return []
    if l.lower().startswith('file:'):
        from urllib.request import url2pathname
        rest = l[5:]
        if rest.startswith('//') and not rest.startswith('///'):
            rest = '//' + rest.lstrip('/')          # file://sunucu/paylaşım → UNC
        raw = [url2pathname(rest)]
    else:
        raw = [unquote(l), l] if '%' in l else [l]
    out = []
    for p in raw:
        for q in (p, p.split('#')[0]):              # 'dosya.pdf#page=5'
            q = q.replace('/', os.sep).replace('\\', os.sep)
            if q and q not in out:
                out.append(q)
    return out


class FileIndex:
    def __init__(self, folder):
        self.folder = folder
        self.files = []
        if folder and os.path.isdir(folder):
            for root, _, names in os.walk(folder):
                for n in names:
                    if n.lower().endswith(EXTS) and not n.startswith('~$'):
                        self.files.append(os.path.join(root, n))
        self.keys = [norm(os.path.splitext(os.path.basename(f))[0]) for f in self.files]
        self.by_key = {}
        for f, k in zip(self.files, self.keys):
            self.by_key.setdefault(k, f)

    def open_link(self, link, base_dir):
        """Köprü Excel'de tıklanınca açılacak dosya; açılmıyorsa None. Excel göreli yolları çalışma kitabının klasörüne
        göre çözer; 'file:///' adresleri, %20 gibi kodlamalar ve '#sayfa=5' gibi ekler de desteklenir."""
        for rel in link_paths(link):
            cands = [rel] if os.path.isabs(rel) else \
                [os.path.join(b, rel) for b in (base_dir, os.path.dirname(self.folder or '')) if b]
            for p in cands:
                p = os.path.normpath(p)
                if os.path.isfile(p):
                    return p
        return None

    def resolve(self, link, dosya, base_dir):
        """(yol, durum) — durum: 'ok' | 'dosya-adiyla' | 'benzer' | 'yok'"""
        if link and link_kind(link) == 'dosya':
            p = self.open_link(link, base_dir)
            if p:
                return p, 'ok'
            paths = link_paths(link)
            name = os.path.splitext(os.path.basename(paths[0]))[0] if paths else dosya
        else:
            name = dosya
        k = norm(name or dosya or '')
        if not k:
            return None, 'yok'
        if k in self.by_key:
            return self.by_key[k], 'dosya-adiyla' if link else 'ok'
        if self.keys:
            r = process.extractOne(k, self.keys, scorer=fuzz.ratio, score_cutoff=88)
            if r:
                return self.files[r[2]], 'benzer'
        return None, 'yok'


def check_link(link, dosya, base_dir, idx):
    """Tek bir köprüyü Excel'de tıklanmış gibi dener. (durum, açılan dosya yolu ya da None, ipucu)
    durum: 'ok' | 'farkli' (açılıyor ama DOSYA ADI sütunundakinden başka dosya) | 'kirik' | 'web' | 'formul' | 'ic' | 'yok'"""
    if not link:
        return 'yok', None, ''
    kind = link_kind(link)
    if kind != 'dosya':
        return kind, None, ''
    p = idx.open_link(link, base_dir)
    if p is None:
        hint = ''
        if idx.files:
            q, _ = idx.resolve(link, dosya, base_dir)
            if not q and dosya:
                q, _ = idx.resolve(None, dosya, base_dir)     # DOSYA ADI sütunundaki adla
            if q:
                hint = f' — klasörde benzer dosya var: {os.path.relpath(q, idx.folder)}'
        return 'kirik', None, hint
    # köprü açılıyor; DOSYA ADI sütunuyla aynı dosyaya mı gidiyor?
    if dosya:
        stem = norm(os.path.splitext(os.path.basename(p))[0])
        if stem != norm(os.path.splitext(dosya)[0]) and fuzz.ratio(stem, norm(dosya)) < 90:
            return 'farkli', p, ''
    return 'ok', p, ''


def audit_links(A, base_dir, idx=None):
    """Bilgiler Listesi'ndeki HER satırın köprüsünü (KAYNAK GÖSTER) Excel'de tıklanmış gibi dener.
    Bulgular Excel bulgularına eklenir; her biri sorunlu hücrelerin listesini taşır (◀ ▶ ile gezilir).
    Kaynak klasörü seçilmemiş olsa da çalışır (köprüler Excel dosyasının klasörüne göre çözülür)."""
    import html
    idx = idx or FileIndex(None)
    broken, other_file, formula, web = [], [], [], []
    for r in A.rows:
        if not r.link:
            continue
        col = r.link_col or 'E'
        st, p, hint = check_link(r.link, r.dosya, base_dir, idx)
        if st == 'web':
            web.append((r, col))
        elif st == 'formul':
            formula.append((r, col))
        elif st == 'kirik':
            broken.append((r, col, hint))
        elif st == 'farkli':
            other_file.append((r, col, os.path.basename(p)))
    ex = A.excel_findings
    esc = html.escape
    if broken:
        ex.append(Finding('hata', 'Kırık köprü', 'excel', None,
                          f'{len(broken)} satırdaki köprü (KAYNAK GÖSTER) açılmıyor: hedef dosya yok ya da taşınmış',
                          detail='<br>'.join(f'{r.row}. satır ({col}{r.row}), {r.num}. dipnot: hedef “{esc(r.link)}” bulunamadı'
                                             f'{esc(h)}' for r, col, h in broken[:300]),
                          rows=[(r.row, col) for r, col, _ in broken]))
    if other_file:
        ex.append(Finding('uyari', 'Kırık köprü', 'excel', None,
                          f'{len(other_file)} satırda köprü açılıyor ama DOSYA ADI sütunundakinden farklı bir dosyaya gidiyor',
                          detail='<br>'.join(f'{r.row}. satır ({col}{r.row}): köprü “{esc(name)}” dosyasını açıyor, '
                                             f'DOSYA ADI sütununda “{esc(r.dosya)}” yazıyor' for r, col, name in other_file[:300]),
                          rows=[(r.row, col) for r, col, _ in other_file]))
    if formula:
        ex.append(Finding('uyari', 'Kırık köprü', 'excel', None,
                          f'{len(formula)} satırda köprü =HYPERLINK formülüyle başka hücreden hesaplanıyor; program bu köprüleri denetleyemedi',
                          rows=[(r.row, col) for r, col in formula]))
    if web:
        ex.append(Finding('bilgi', 'Dosya bağlantısı', 'excel', None,
                          f'{len(web)} satırdaki köprü bir web adresine gidiyor; program internete bağlanmadığı için bunlar denetlenmedi',
                          detail='<br>'.join(f'{r.row}. satır: {esc(r.link)}' for r, col in web[:100]),
                          rows=[(r.row, col) for r, col in web]))
    n_ok = sum(1 for r in A.rows if r.link) - len(broken) - len(formula) - len(web)
    A.link_stats = {'toplam': sum(1 for r in A.rows if r.link), 'acilan': n_ok, 'kirik': len(broken),
                    'farkli': len(other_file), 'formul': len(formula), 'web': len(web)}


def audit_files(A, folder, base_dir):
    """A.sources için dosya yollarını çözer, bulguları A.file_findings içine yazar."""
    idx = FileIndex(folder)
    A.file_index = idx
    A.source_paths = {}
    out = []
    used = set()
    audit_links(A, base_dir, idx)
    if not idx.files:
        out.append(Finding('uyari', 'Dosya bağlantısı', 'dosya', None,
                           f'Kaynak klasörü bulunamadı ya da boş: {folder or "(seçilmedi)"}'))
        A.file_findings = out
        return out
    for s in A.sources:
        path, st = idx.resolve(s.link, s.dosya, base_dir)
        A.source_paths[s.sid] = path
        if path:
            used.add(os.path.normcase(path))
        first = min([r.num for r in s.rows if isinstance(r.num, int)] or [0])
        if st == 'yok':
            out.append(Finding('hata', 'Kırık köprü', 'dosya', s.sid,
                               f'{s.sid} ({first}. dipnot): kaynağın dosyası klasörde bulunamadı — {s.dosya or s.link}'))
        elif st == 'benzer':
            out.append(Finding('uyari', 'Kırık köprü', 'dosya', s.sid,
                               f'{s.sid} ({first}. dipnot): köprü kırık, en benzer dosya kullanıldı: {os.path.basename(path)}'))
        elif st == 'dosya-adiyla':
            out.append(Finding('uyari', 'Kırık köprü', 'dosya', s.sid,
                               f'{s.sid} ({first}. dipnot): Excel köprüsü açılmıyor ama dosya adı klasörde var: {os.path.basename(path)}'))
    orphans = [f for f in idx.files if os.path.normcase(f) not in used]
    if orphans:
        out.append(Finding('bilgi', 'Atıfsız dosya', 'dosya', None,
                           f'Klasörde {len(orphans)} dosya hiçbir kaynağa bağlı değil (tezde kullanılmıyor olabilir)',
                           detail='<br>'.join(os.path.relpath(f, folder) for f in sorted(orphans)[:400])))
    A.file_findings = out
    return out


def first_page(loc):
    m = re.search(r'(?:s\.|ss\.)\s*(\d+)', loc or '')
    return int(m.group(1)) if m else None


def guess_offset(page_count, page_texts, page_range=None):
    """Basılı sayfa → PDF sayfası kayması (pdf_index = basılı - 1 - kayma ... yerine: pdf_sayfa = basılı - kayma).
    1) Makalenin kaynakça aralığı PDF sayfa sayısına uyuyorsa: kayma = başlangıç - 1.
    2) Sayfaların üst/alt satırlarındaki sayılardan çoğunluk kayması."""
    if page_range and page_count:
        a, b = page_range
        if abs((b - a + 1) - page_count) <= 2:
            return a - 1, 'aralık'
    votes = {}
    for i, txt in enumerate(page_texts or []):
        if not txt:
            continue
        lines = [l.strip() for l in txt.splitlines() if l.strip()]
        cand = lines[:3] + lines[-3:]
        for l in cand:
            for m in re.finditer(r'(?<![\d.])(\d{1,4})(?![\d.])', l):
                n = int(m.group(1))
                if 0 < n < 5000 and len(l) < 80:
                    off = n - (i + 1)
                    votes[off] = votes.get(off, 0) + 1
    if votes:
        off, v = max(votes.items(), key=lambda x: x[1])
        if v >= max(2, len(page_texts) // 4):
            return off, 'metin'
    return 0, 'yok'
