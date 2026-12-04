"""Açık Word belgesinde ilgili dipnota ya da metne, Excel'de ilgili hücreye gider (yalnızca Windows, pywin32 ile)."""
import os
import re
import sys

WD_ACTIVE_END_PAGE = 3          # wdActiveEndPageNumber
WD_ACTIVE_END_ADJ_PAGE = 1      # wdActiveEndAdjustedPageNumber (sayfa numaralandırması dikkate alınır)
XL_MINIMIZED, XL_NORMAL = -4140, -4143
GA_ROOT = 2


class WordLinkError(Exception):
    pass


def available():
    if sys.platform != 'win32':
        return False, 'Word/Excel bağlantısı yalnızca Windows’ta çalışır.'
    try:
        import win32com.client  # noqa: F401
        return True, ''
    except ImportError:
        return False, 'pywin32 kurulu değil. kurulum.bat dosyasını yeniden çalıştırın.'


def _norm(s):
    return re.sub(r'\s+', ' ', (s or '').replace('\r', ' ').replace('\x02', '')).strip()


def _allow_foreground():
    """Word/Excel kendi Activate çağrısıyla öne geçebilsin (Windows, öndeki program izin vermezse engeller)."""
    try:
        import ctypes
        ctypes.windll.user32.AllowSetForegroundWindow(ctypes.c_uint32(0xFFFFFFFF))   # ASFW_ANY
    except Exception:
        pass


def _find_window(cls, title_part):
    """Sınıf adı ve başlığına göre üst düzey pencere (Hwnd özelliği olmayan eski sürümler için)."""
    import win32gui
    found = []

    def cb(h, _):
        if win32gui.IsWindowVisible(h) and win32gui.GetClassName(h) == cls and title_part in win32gui.GetWindowText(h):
            found.append(h)
    win32gui.EnumWindows(cb, None)
    return found[0] if found else None


def bring_to_front(hwnd):
    """Pencereyi (simge durumundaysa geri getirip) ön plana alır. Alt pencere tutamacı verilirse üst pencereye çıkar."""
    if not hwnd:
        return
    try:
        import win32api
        import win32con
        import win32gui
        import win32process
    except ImportError:
        return
    try:
        root = win32gui.GetAncestor(hwnd, GA_ROOT) or hwnd
        win32gui.ShowWindow(root, win32con.SW_RESTORE if win32gui.IsIconic(root) else win32con.SW_SHOW)
        fg = win32gui.GetForegroundWindow()
        if fg == root:
            return
        # öndeki pencerenin giriş kuyruğuna bağlanınca Windows'un ön plana geçiş kilidi aşılır
        fg_thread = win32process.GetWindowThreadProcessId(fg)[0] if fg else 0
        me = win32api.GetCurrentThreadId()
        attached = False
        if fg_thread and fg_thread != me:
            try:
                win32process.AttachThreadInput(me, fg_thread, True)
                attached = True
            except Exception:
                pass
        try:
            win32gui.BringWindowToTop(root)
            win32gui.SetForegroundWindow(root)
        finally:
            if attached:
                win32process.AttachThreadInput(me, fg_thread, False)
    except Exception:
        pass


# ---------------------------------------------------------------------- Word

def _word_and_doc(path):
    import win32com.client
    _allow_foreground()
    try:
        word = win32com.client.GetActiveObject('Word.Application')
    except Exception:
        word = win32com.client.Dispatch('Word.Application')
    target = os.path.normcase(os.path.abspath(path))
    doc = None
    for i in range(1, word.Documents.Count + 1):
        d = word.Documents(i)
        try:
            if os.path.normcase(os.path.abspath(d.FullName)) == target:
                doc = d
                break
        except Exception:
            continue
    if doc is None:
        doc = word.Documents.Open(os.path.abspath(path))
    word.Visible = True
    return word, doc


def _show(word, doc, rng):
    doc.Activate()
    rng.Select()
    try:
        word.ActiveWindow.ScrollIntoView(word.Selection.Range, True)
    except Exception:
        pass
    try:
        if word.ActiveWindow.WindowState == 2:      # wdWindowStateMinimize
            word.ActiveWindow.WindowState = 0       # wdWindowStateNormal
    except Exception:
        pass
    try:
        word.Activate()
    except Exception:
        pass
    try:
        hwnd = word.ActiveWindow.Hwnd
    except Exception:
        hwnd = _find_window('OpusApp', os.path.splitext(doc.Name)[0])
    bring_to_front(hwnd)
    try:
        adj = word.Selection.Information(WD_ACTIVE_END_ADJ_PAGE)
        phys = word.Selection.Information(WD_ACTIVE_END_PAGE)
        return adj, phys
    except Exception:
        return None, None


def goto_footnote(path, num, text_hint='', target='ref'):
    """num. dipnota gider. target='ref' metindeki numarayı, 'text' dipnot metnini seçer.
    Word'deki sıra kaymışsa dipnot metnine bakarak doğru olanı bulur. (sayfa, fiziksel sayfa, not) döndürür."""
    ok, msg = available()
    if not ok:
        raise WordLinkError(msg)
    word, doc = _word_and_doc(path)
    fns = doc.Footnotes
    n = fns.Count
    hint = _norm(text_hint)[:60]
    chosen = None
    note = ''
    if 1 <= num <= n:
        f = fns(num)
        if not hint or _norm(f.Range.Text)[:60] == hint:
            chosen = f
    if chosen is None and hint:
        for i in range(1, n + 1):
            f = fns(i)
            if _norm(f.Range.Text)[:60] == hint:
                chosen = f
                note = f'Word’de bu dipnot {i}. sırada (tarama sonrası belge değişmiş; yeniden taramak iyi olur).'
                break
    if chosen is None:
        if 1 <= num <= n:
            chosen = fns(num)
            note = 'Dipnot metni taramadakinden farklı; belge değişmiş olabilir.'
        else:
            raise WordLinkError(f'Word belgesinde {num}. dipnot yok (toplam {n}). Belge değişmiş olabilir; yeniden tarayın.')
    rng = chosen.Reference if target == 'ref' else chosen.Range
    adj, phys = _show(word, doc, rng)
    return adj, phys, note


def _find_text(s):
    """Word Bul metni: ^ kaçırılır, bölünmez boşluk ^s, sekme ^t (yoksa bu karakterleri içeren metin bulunmaz)."""
    s = re.sub(r'[ \r\n]+', ' ', (s or '').replace('\x02', '')).strip()
    return s.replace('^', '^^').replace('\xa0', '^s').replace('\t', '^t')


def goto_text(path, snippet, from_end=False, paragraph=False):
    """Ana metinde verilen parçayı bulup seçer. from_end: belgenin sonundan geriye arar (kaynakça belgenin sonundadır;
    aynı metin gövdede de geçse kaynakçadaki bulunur). paragraph: bulunan yerin bütün paragrafını seçer."""
    ok, msg = available()
    if not ok:
        raise WordLinkError(msg)
    word, doc = _word_and_doc(path)
    raw = re.sub(r'[ \r\n]+', ' ', snippet or '').strip()
    # Word Bul en çok 255 karakter alır
    for n in (120, 60, 35):
        cand = _find_text(raw[:n])
        if not cand.strip() or (n < 120 and len(raw) <= n):
            continue
        rng = doc.Content
        if from_end:
            rng.Collapse(0)         # wdCollapseEnd: belgenin sonundan geriye
        fnd = rng.Find
        fnd.ClearFormatting()
        # konumsal: FindText, MatchCase, MatchWholeWord, MatchWildcards, MatchSoundsLike, MatchAllWordForms, Forward, Wrap
        if fnd.Execute(cand, True, False, False, False, False, not from_end, 0):
            if paragraph:
                try:
                    rng = rng.Paragraphs(1).Range
                except Exception:
                    pass
            adj, phys = _show(word, doc, rng)
            return adj, phys, ''
    raise WordLinkError('Metin Word belgesinde bulunamadı; belge taramadan sonra değişmiş olabilir.')


# ---------------------------------------------------------------------- Excel

def read_links_live(path, sheet, rows, cols=('E', 'F')):
    """Liste AÇIK bir Excel'de yüklüyse köprüleri oradan (kaydedilmemiş değişikliklerle) okur: {satır: (köprü, sütun)}.
    Excel çalışmıyorsa ya da dosya açık değilse None döner; Excel'i asla başlatmaz."""
    if sys.platform != 'win32':
        return None
    try:
        import win32com.client
        xl = win32com.client.GetActiveObject('Excel.Application')
    except Exception:
        return None
    target = os.path.normcase(os.path.abspath(path))
    wb = None
    try:
        for i in range(1, xl.Workbooks.Count + 1):
            w = xl.Workbooks(i)
            if os.path.normcase(os.path.abspath(w.FullName)) == target:
                wb = w
                break
        if wb is None:
            return None
        try:
            ws = wb.Worksheets(sheet) if sheet else wb.Worksheets(1)
        except Exception:
            ws = wb.Worksheets(1)
        from ..registry import _formula_link
        out = {}
        for r in rows:
            out[r] = (None, '')
            for c in cols:
                cell = ws.Range(f'{c}{r}')
                if cell.Hyperlinks.Count:
                    h = cell.Hyperlinks(1)
                    addr = h.Address or ('#' + h.SubAddress if h.SubAddress else '')
                    if addr:
                        out[r] = (addr, c)
                        break
                f = _formula_link(cell.Formula if cell.HasFormula else None)
                if f is not None:
                    out[r] = (f[0], c)
                    break
        return out
    except Exception:
        return None   # Excel hücre düzenleme kipindeyse vb. → dosyadan okunur

def goto_cell(path, sheet, row, col='B'):
    """Excel'de (açık değilse açarak) sheet sayfasındaki col+row hücresini seçer ve pencereyi öne getirir.
    Seçilen hücrenin adresini (ör. 'B12') döndürür."""
    ok, msg = available()
    if not ok:
        raise WordLinkError(msg)
    import win32com.client
    _allow_foreground()
    try:
        xl = win32com.client.GetActiveObject('Excel.Application')
    except Exception:
        xl = win32com.client.Dispatch('Excel.Application')
    target = os.path.normcase(os.path.abspath(path))
    wb = None
    try:
        for i in range(1, xl.Workbooks.Count + 1):
            w = xl.Workbooks(i)
            try:
                if os.path.normcase(os.path.abspath(w.FullName)) == target:
                    wb = w
                    break
            except Exception:
                continue
        if wb is None:
            wb = xl.Workbooks.Open(os.path.abspath(path))
    except Exception as e:
        raise WordLinkError('Excel dosyayı açamadı. Excel’de bir hücre düzenleniyorsa (imleç hücre içindeyse) '
                            f'Esc’ye basıp yeniden deneyin.\n\n{e}')
    xl.Visible = True
    try:
        ws = wb.Worksheets(sheet) if sheet else wb.Worksheets(1)
    except Exception:
        ws = wb.Worksheets(1)
    try:
        if xl.WindowState == XL_MINIMIZED:
            xl.WindowState = XL_NORMAL
    except Exception:
        pass
    wb.Activate()
    ws.Activate()
    cell = ws.Range(f'{col}{row}')
    cell.Select()
    try:
        win = xl.ActiveWindow
        win.ScrollRow = max(1, row - 3)
        win.ScrollColumn = 1
    except Exception:
        pass
    try:
        hwnd = xl.Hwnd
    except Exception:
        hwnd = _find_window('XLMAIN', os.path.splitext(os.path.basename(path))[0])
    bring_to_front(hwnd)
    return cell.Address(False, False)
