"""
Bot Alan Personelleri Isaretle
==============================
Kok klasordeki '2026 BOT ALMIS PERSONEL LISTESI.xlsx' dosyasinda adi gecen
personellerin tum renk klasorlerindeki OLUSTURULAN/AD SOYAD.docx belgelerinde
STL-9040-S3-BOT-STARLINE icerikli hucreyi gri + ustu cizili yapar.

Kullanim:
    python bot_alanlari_isaretle.py

Idempotent: zaten isaretlenmis olanlari atlar, tekrar tekrar calistirilabilir.
"""

from pathlib import Path
import sys

BASE_DIR = Path(__file__).parent.resolve()
BOT_LISTESI = BASE_DIR / "2026 BOT ALMIŞ PERSONEL LİSTESİ.xlsx"
BOT_TEXT = "STL-9040-S3-BOT-STARLİNE"
GRI_RENK = (0x80, 0x80, 0x80)


def tr_upper(s):
    """Turkce-dogru buyuk harf donusumu (i -> I, i -> I)."""
    return s.translate(str.maketrans('iı', 'İI')).upper()


def normalize(name):
    """Isimleri eslestirmek icin tek formata indirge: bosluk topla + TR upper."""
    return tr_upper(" ".join(str(name).split())).strip()


def read_bot_listesi():
    """Boot Excel'inden normalize edilmis isim seti dondur."""
    import openpyxl
    wb = openpyxl.load_workbook(BOT_LISTESI, data_only=True)
    ws = wb.active
    names = set()
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue
        if row and row[0]:
            names.add(normalize(row[0]))
    return names


def find_bot_cell(doc):
    """Belgedeki BOT_TEXT iceren tablo hucresini bul."""
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if BOT_TEXT in cell.text:
                    return cell
    return None


def is_already_marked(cell):
    """Hucredeki ilk anlamli run gri ise zaten isaretli demektir."""
    from docx.shared import RGBColor
    target = RGBColor(*GRI_RENK)
    for para in cell.paragraphs:
        for run in para.runs:
            if not run.text.strip():
                continue
            return run.font.color is not None and run.font.color.rgb == target
    return False


def mark_cell(cell):
    """Hucredeki tum metni gri + ustu cizili yap."""
    from docx.shared import RGBColor
    gri = RGBColor(*GRI_RENK)
    for para in cell.paragraphs:
        for run in para.runs:
            run.font.color.rgb = gri
            run.font.strike = True


def process_folder(klasor, bot_set):
    """Bir renk klasorunun OLUSTURULAN'ini isle.
    Returns: (yeni_isaretlendi, zaten_isaretli, listede_degil, matched_set)."""
    from docx import Document

    olusturulan = klasor / "OLUSTURULAN"
    if not olusturulan.is_dir():
        return 0, 0, 0, set()

    yeni = 0
    zaten = 0
    listede_degil = 0
    matched = set()

    for docx_path in sorted(olusturulan.glob("*.docx")):
        if docx_path.name.startswith("~$"):
            continue
        ad_norm = normalize(docx_path.stem)
        if ad_norm not in bot_set:
            listede_degil += 1
            continue

        matched.add(ad_norm)
        try:
            doc = Document(str(docx_path))
            cell = find_bot_cell(doc)
            if cell is None:
                print(f"  UYARI {docx_path.name}: BOT satiri bulunamadi")
                continue
            if is_already_marked(cell):
                zaten += 1
                continue
            mark_cell(cell)
            doc.save(str(docx_path))
            print(f"  OK    {docx_path.name}")
            yeni += 1
        except Exception as e:
            print(f"  HATA  {docx_path.name}: {e}")

    return yeni, zaten, listede_degil, matched


def main():
    if not BOT_LISTESI.is_file():
        sys.exit(f"HATA: Boot listesi bulunamadi: {BOT_LISTESI}")

    bot_set = read_bot_listesi()
    print(f"Boot listesi: {len(bot_set)} kisi (kok klasordeki Excel'den)")
    print()

    renk_klasorleri = [
        d for d in BASE_DIR.iterdir()
        if d.is_dir() and (d / "OLUSTURULAN").is_dir()
    ]
    if not renk_klasorleri:
        sys.exit("HATA: OLUSTURULAN iceren renk klasoru bulunamadi")

    toplam_yeni = toplam_zaten = toplam_listede_degil = 0
    all_matched = set()

    for klasor in sorted(renk_klasorleri):
        print(f"--- {klasor.name} ---")
        yeni, zaten, listede_degil, matched = process_folder(klasor, bot_set)
        all_matched |= matched
        toplam_yeni += yeni
        toplam_zaten += zaten
        toplam_listede_degil += listede_degil
        print(f"  yeni: {yeni}, zaten isaretli: {zaten}, listede degil: {listede_degil}")
        print()

    print("=" * 50)
    print(f"TOPLAM yeni isaretlendi : {toplam_yeni}")
    print(f"TOPLAM zaten isaretliydi: {toplam_zaten}")
    print(f"TOPLAM listede degil    : {toplam_listede_degil}")
    print()

    eslesmeyen = sorted(bot_set - all_matched)
    if eslesmeyen:
        print(f"Boot listesinde olup hicbir renk klasorunde docx'i olmayan {len(eslesmeyen)} kisi:")
        for ad in eslesmeyen:
            print(f"  - {ad}")
        print()
        print("(Excel'de yazim hatasi olabilir, kontrol et.)")
    else:
        print("Boot listesindeki herkes en az bir renk klasorunde bulundu.")


if __name__ == "__main__":
    main()
