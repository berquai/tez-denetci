"""Bulgunun YERİ: hatanın tezin neresinde (dipnot, gövde, KAYNAKÇA bölümü) ya da Bilgiler Listesi'nin (Excel)
hangi satır/sütununda olduğunu kullanıcının arama yapmasına gerek bırakmadan söyler.
Bulgu mesajları değiştirilmez (incelendi/kaldır işaretleri mesaja bağlıdır); yer bilgisi ayrı bir satır olarak gösterilir."""

EXCEL_COLS = {'A': 'NO', 'B': 'TAM DİPNOT', 'C': 'KISA DİPNOT', 'D': 'KAYNAKÇA', 'E': 'KAYNAK (köprü)', 'F': 'DOSYA ADI'}


def _short(t, n=60):
    t = ' '.join((t or '').split())
    return t if len(t) <= n else t[:n] + '…'


def excel_cell(col, row=None):
    name = EXCEL_COLS.get(col, col)
    return (f'{row}. satır, ' if row else '') + f'{name} ({col}) sütunu'


def place(A, f):
    """Bulgunun yerini anlatan tek satırlık metin (düz metin, HTML değil)."""
    w, ref = f.where, f.ref
    if w == 'dipnot':
        fn = A.doc.footnotes[ref - 1] if isinstance(ref, int) and 0 < ref <= len(A.doc.footnotes) else None
        head = f' (“{_short(fn.heading, 50)}” başlığı altında)' if fn is not None and fn.heading else ''
        return f'Tezde {ref}. dipnotun metni{head}'
    if w == 'govde':
        if f.cat == 'Dipnot konumu' and isinstance(ref, int):
            return f'Tezin gövde metni, {ref}. dipnot numarasının hemen önü (metindeki üst simge numara)'
        if isinstance(ref, list):
            return 'Tezin gövde metni: ' + ' ve '.join(f'{n}.' for n in ref) + ' dipnotların bulunduğu cümleler'
        if isinstance(ref, int) and 0 <= ref < len(A.doc.body):
            p = A.doc.body[ref]
            head = f'“{_short(p.heading, 50)}” başlığı altındaki paragraf' if p.heading else 'paragraf'
            return f'Tezin gövde metni, {head}: “{_short(p.rt.text, 50)}”'
        if isinstance(ref, int):
            return f'Tezin gövde metni, {ref}. dipnotun metindeki yeri'
        return 'Tezin gövde metni'
    if w == 'kaynakca':
        if isinstance(ref, int) and 0 <= ref < len(A.doc.bib):
            return f'Tezin KAYNAKÇA bölümü, {ref + 1}. girdi: “{_short(A.doc.bib[ref].rt.text)}”'
        if isinstance(ref, str):
            return ('Excel’den üretilen YENİ kaynakça (tezdeki kaynakça değil); kaynağın Bilgiler Listesi’ndeki '
                    'KAYNAKÇA (D) sütunundan')
        if f.cat == 'Kütükte yok':
            return 'Tezin KAYNAKÇA bölümü (bu girdinin Bilgiler Listesi’nde karşılığı yok)'
        return 'Tezin KAYNAKÇA bölümü'
    if w == 'excel':
        rows = f.rows or []
        if len(rows) > 1:
            return f'Bilgiler Listesi (Excel), {len(rows)} satır — ◀ ▶ ile satırlar arasında gezinin'
        if rows:
            r, c = rows[0]
            return 'Bilgiler Listesi (Excel), ' + excel_cell(c, r)
        if isinstance(ref, int):
            return f'Bilgiler Listesi (Excel), {ref}. satır'
        return 'Bilgiler Listesi (Excel), bütün liste'
    if w == 'dosya':
        return 'Kaynak klasörü / Bilgiler Listesi’ndeki dosya köprüsü' + (f' ({ref})' if ref else '')
    if w == 'genel':
        if f.cat == 'Kaynakça':
            return f'Tezin KAYNAKÇA bölümü — bu girdi orada YOK ({ref}. dipnotta atıf yapılan kaynak)'
        if isinstance(ref, list):
            return 'Tezde ' + ', '.join(f'{n}.' for n in ref) + ' dipnotlar'
        return 'Tezin bütünü'
    return ''
