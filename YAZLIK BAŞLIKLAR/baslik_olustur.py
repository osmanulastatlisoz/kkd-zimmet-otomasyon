"""
TCH Yazlık Başlık (Etiket) Oluşturma Scripti
=============================================
Kullanım:
    Bu script BAŞLIKLAR.xlsx (ve istenirse ÖRNEK BAŞLIK.docx) ile aynı klasörde
    olmalı. Terminalde:

        python baslik_olustur.py

İşleyiş:
    Excel'deki HER satır (MALZEME ADI + BEDEN) için ayrı bir Word belgesi üretir.
    Her belge ÖRNEK BAŞLIK.docx ile aynı görünümdedir (yatay/landscape A4,
    ortalanmış, kalın Calibri) ve GARANTİLİ olarak tek sayfaya sığar:
      - Malzeme adı tek satıra sığacak şekilde yazı boyutu otomatik ayarlanır
        (üst sınır = örnekteki 100pt; gerekirse küçültülür).
      - İki satır (malzeme + beden) sayfaya dikey olarak ortalanır.

    Belgeler OLUSTURULAN/ alt klasörüne, Excel sırasını koruyan numara önekiyle
        "001 - MALZEME - BEDEN.docx"
    formatında kaydedilir. Bu numara YALNIZCA dosya adındadır; basılan sayfada
    GÖRÜNMEZ. baslik_yazdir.py bu numarayı kullanarak belgeleri TERS sırada
    (Excel'in tersi) yazdırır.

Excel formatı (ilk sayfa):
    1. satır : başlık (atlanır)
    A kolonu : MALZEME ADI
    B kolonu : BEDEN
"""

import os
import math
from pathlib import Path

BASE_DIR = Path(__file__).parent.resolve()
OLUSTURULAN_DIR = BASE_DIR / "OLUSTURULAN"

# ---- ÖRNEK BAŞLIK.docx bulunamazsa kullanılacak varsayılan görünüm ----------
# (A4 landscape, 2.5 cm kenar boşluğu, kalın Calibri, 100pt = örnekteki değerler)
DEFAULT_GEOM = {
    "w": 10692130, "h": 7560310,          # A4 yatay (EMU)
    "l": 899795, "r": 899795,             # sol/sağ kenar boşluğu (2.5 cm)
    "t": 899795, "b": 899795,             # üst/alt kenar boşluğu (2.5 cm)
    "max_pt": 100.0,                      # yazı boyutu üst sınırı
    "font": "Calibri",
}

WIDTH_SAFETY = 0.95   # kullanılabilir genişliğin %95'i hedeflenir (kenara değmesin)
MIN_PT = 24.0         # güvenlik alt sınırı (pratikte hiç gerekmez)
EMU_PER_PT = 12700


# --------------------------------------------------------------------------- #
#  Dosya bulma                                                                 #
# --------------------------------------------------------------------------- #
def find_excel():
    """Klasördeki tek xlsx'i bul."""
    xlsx_files = [f for f in BASE_DIR.glob("*.xlsx") if not f.name.startswith("~$")]
    if len(xlsx_files) != 1:
        raise SystemExit(
            f"HATA: Klasörde tam olarak 1 .xlsx olmalı. Bulunan: {len(xlsx_files)}\n"
            f"  {[f.name for f in xlsx_files]}"
        )
    return xlsx_files[0]


def read_geometry():
    """ÖRNEK BAŞLIK.docx varsa sayfa boyutu / kenar boşluğu / yazı boyutunu ondan
    al; yoksa DEFAULT_GEOM kullan. Böylece çıktı örnekle birebir aynı görünür."""
    geom = dict(DEFAULT_GEOM)
    docs = [f for f in BASE_DIR.glob("*.docx") if not f.name.startswith("~$")]
    if not docs:
        return geom
    # adında ÖRNEK / ORNEK geçeni tercih et
    docs.sort(key=lambda f: (0 if "ÖRNEK" in f.name.upper()
                             or "ORNEK" in f.name.upper() else 1, f.name))
    try:
        from docx import Document
        d = Document(str(docs[0]))
        s = d.sections[0]
        w, h = int(s.page_width), int(s.page_height)
        if w < h:                       # her zaman yatay olsun (geniş > yüksek)
            w, h = h, w
        geom.update(w=w, h=h,
                    l=int(s.left_margin), r=int(s.right_margin),
                    t=int(s.top_margin), b=int(s.bottom_margin))
        # İlk dolu run'dan yazı boyutu (üst sınır) ve font adı
        for p in d.paragraphs:
            done = False
            for run in p.runs:
                if run.text.strip() and run.font.size:
                    geom["max_pt"] = run.font.size / EMU_PER_PT
                    if run.font.name:
                        geom["font"] = run.font.name
                    done = True
                    break
            if done:
                break
        print(f"Örnek görünüm: {docs[0].name} "
              f"(maks {geom['max_pt']:.0f}pt, {geom['font']})")
    except Exception as e:
        print(f"  (ÖRNEK okunamadı, varsayılan görünüm kullanılacak: {e})")
    return geom


# --------------------------------------------------------------------------- #
#  Excel okuma                                                                 #
# --------------------------------------------------------------------------- #
def beden_to_text(val):
    """Beden hücresini metne çevir (48 -> '48', 48.0 -> '48', 'S' -> 'S')."""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def read_items(xlsx_path):
    """Excel'i oku, Excel sırasını koruyarak (malzeme, beden) listesi döndür."""
    import openpyxl
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb.worksheets[0]
    items = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:                       # başlık satırı
            continue
        if not row or row[0] is None or len(row) < 2 or row[1] is None:
            continue
        material = str(row[0]).strip()
        beden = beden_to_text(row[1])
        if not material or not beden:
            continue
        items.append((material, beden))
    return items


# --------------------------------------------------------------------------- #
#  Yazı boyutu hesaplama (metin tek satıra sığsın)                             #
# --------------------------------------------------------------------------- #
def _bold_font_file(font_name):
    """Font adına karşılık gelen KALIN .ttf dosyasını Windows/Fonts'ta bul."""
    win = os.environ.get("WINDIR", r"C:\Windows")
    fn = font_name.lower().replace(" ", "")
    mapping = {
        "calibri": "calibrib.ttf", "arial": "arialbd.ttf",
        "timesnewroman": "timesbd.ttf", "tahoma": "tahomabd.ttf",
        "verdana": "verdanab.ttf", "segoeui": "segoeuib.ttf",
    }
    candidates = []
    if fn in mapping:
        candidates.append(mapping[fn])
    candidates += ["calibrib.ttf", "arialbd.ttf"]   # son çare
    for c in candidates:
        p = os.path.join(win, "Fonts", c)
        if os.path.exists(p):
            return p
    return None


def _text_width_em(text, font_path):
    """Metnin genişliğini 'em' cinsinden döndür (boyuttan bağımsız oran).
    PIL varsa gerçek font metriğini kullanır; yoksa kaba bir tahmin yapar."""
    if font_path:
        try:
            from PIL import ImageFont
            ref = 1000
            f = ImageFont.truetype(font_path, ref)
            return f.getlength(text) / ref
        except Exception:
            pass
    # PIL/font yoksa: kabaca büyük harf ~0.62em, boşluk ~0.28em (biraz cömert)
    return sum(0.28 if ch == " " else 0.62 for ch in text)


def fit_size(text, usable_w_pt, max_pt, font_path):
    """'text' tek satıra sığacak en büyük punto (üst sınır max_pt).
    Yarım puntoya yuvarlanır (Word yarım punto hassasiyetinde saklar)."""
    w_em = _text_width_em(text, font_path)
    if w_em <= 0:
        return max_pt
    size = usable_w_pt * WIDTH_SAFETY / w_em
    size = min(max_pt, size)
    size = math.floor(size * 2) / 2          # 0.5 punto adımına yuvarla (aşağı)
    return max(MIN_PT, size)


# --------------------------------------------------------------------------- #
#  Word belgesi üretimi                                                        #
# --------------------------------------------------------------------------- #
def _set_vertical_center(section):
    """Sayfa içeriğini dikey olarak ortala (sectPr/w:vAlign = center)."""
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    sectPr = section._sectPr
    vAlign = sectPr.find(qn("w:vAlign"))
    if vAlign is None:
        vAlign = OxmlElement("w:vAlign")
        sectPr.append(vAlign)
    vAlign.set(qn("w:val"), "center")


def _add_centered_line(doc, text, size_pt, font_name):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt, RGBColor
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    r = p.add_run(text)
    r.bold = True
    r.font.name = font_name
    r.font.size = Pt(size_pt)
    r.font.color.rgb = RGBColor(0, 0, 0)
    return p


def build_doc(material, beden, geom, out_path):
    """Tek bir başlık belgesi oluştur ve kaydet."""
    from docx import Document
    from docx.enum.section import WD_ORIENT
    from docx.shared import Emu

    doc = Document()

    s = doc.sections[0]
    s.orientation = WD_ORIENT.LANDSCAPE
    s.page_width = Emu(geom["w"])
    s.page_height = Emu(geom["h"])
    s.left_margin = Emu(geom["l"])
    s.right_margin = Emu(geom["r"])
    s.top_margin = Emu(geom["t"])
    s.bottom_margin = Emu(geom["b"])
    _set_vertical_center(s)

    # Yeni belgedeki olası boş paragrafları temizle (sadece 2 satır kalsın)
    for p in list(doc.paragraphs):
        p._element.getparent().remove(p._element)

    usable_w_pt = (geom["w"] - geom["l"] - geom["r"]) / EMU_PER_PT
    font_path = _bold_font_file(geom["font"])

    # Malzeme adı tek satıra sığacak boyut; beden de aynı boyutta (örnekteki gibi)
    size_pt = fit_size(material, usable_w_pt, geom["max_pt"], font_path)

    _add_centered_line(doc, material, size_pt, geom["font"])
    _add_centered_line(doc, beden, size_pt, geom["font"])

    doc.save(str(out_path))
    return size_pt


# --------------------------------------------------------------------------- #
def safe_filename(name):
    for ch in '<>:"/\\|?*':
        name = name.replace(ch, "")
    return name.strip()


def main():
    xlsx = find_excel()
    print(f"Excel: {xlsx.name}")
    geom = read_geometry()
    print()

    items = read_items(xlsx)
    if not items:
        raise SystemExit("HATA: Excel'de işlenecek satır bulunamadı.")
    print(f"Başlık sayısı: {len(items)}")
    print()

    OLUSTURULAN_DIR.mkdir(exist_ok=True)
    pad = max(3, len(str(len(items))))     # 001..097 gibi sıfır dolgulu numara

    ok = 0
    for idx, (material, beden) in enumerate(items, start=1):
        stem = safe_filename(f"{idx:0{pad}d} - {material} - {beden}")
        output = OLUSTURULAN_DIR / (stem + ".docx")
        try:
            size_pt = build_doc(material, beden, geom, output)
            note = "" if size_pt >= geom["max_pt"] else f"  (küçültüldü -> {size_pt:.0f}pt)"
            print(f"  OK    {output.name}{note}")
            ok += 1
        except Exception as e:
            print(f"  HATA  {output.name}: {e}")

    print()
    print(f"{ok}/{len(items)} başlık oluşturuldu")
    print(f"Klasör: {OLUSTURULAN_DIR}")
    print()
    print("Yazdırmak için (ters sırada): python baslik_yazdir.py")


if __name__ == "__main__":
    main()
