"""Uji: teks berkarakter kontrol (hasil tempel dari Word/PDF) tidak menggagalkan ekspor Word RPS.

Kasus nyata: unduh RPS gagal dengan ValueError "All strings must be XML compatible" di
fill_pertemuan_table -> set_cell_text(materi). Jalankan: pytest tests/test_ekspor_karakter.py
"""
import os
import sys

import pytest
from docx import Document

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import docx_export as d  # noqa: E402


@pytest.mark.parametrize("mentah, harapan", [
    ("Materi A\x0bMateri B", "Materi A\nMateri B"),      # Shift+Enter di Word
    ("Bab 1\x0cBab 2", "Bab 1\nBab 2"),                 # page break
    ("a\r\nb\rc", "a\nb\nc"),                          # baris gaya Windows/Mac lama
    ("a\x00b\x07c\x1fd", "abcd"),                       # kontrol lain dibuang
    ("a\ufffeb\uffffc", "abc"),                         # bukan karakter
    ("a\ud800b", "ab"),                                 # surrogate tunggal
    ("Tab\ttetap, émoji 😀, ü", "Tab\ttetap, émoji 😀, ü"),  # teks sah tidak berubah
    (None, ""),
    (12, "12"),
])
def test_bersihkan_teks_xml(mentah, harapan):
    assert d.bersihkan_teks_xml(mentah) == harapan


def test_set_cell_text_tidak_gagal_dengan_karakter_kontrol():
    doc = Document()
    sel = doc.add_table(rows=1, cols=1).cell(0, 0)
    d.set_cell_text(sel, "1. Pengantar\x0b2. Konsep\x00 dasar\r\n3. Latihan")
    assert sel.text == "1. Pengantar\n2. Konsep dasar\n3. Latihan"


def test_dokumen_bisa_disimpan_setelah_teks_kotor():
    doc = Document()
    d.set_paragraph_text(doc.add_paragraph("x"), "A\x0bB\x1fC")
    import io
    buf = io.BytesIO()
    doc.save(buf)
    assert buf.getvalue()[:2] == b"PK"


def _data_contoh(materi):
    import pandas as pd
    teks = "Mahasiswa mampu menganalisis dan menerapkan konsep secara sistematis. " * 3
    cpl = [{"kode": k, "deskripsi": teks} for k in ["S8", "P1", "P3", "KU5", "KK2"]]
    return dict(
        prodi="Informatika PJJ S1",
        mk_row={"Nama Mata Kuliah": "Pengantar Data Science", "Kode MK": "260402220", "SKS": 3, "Semester": 4},
        cpl_df=pd.DataFrame({"Kode CPL": [c["kode"] for c in cpl], "Deskripsi CPL": [c["deskripsi"] for c in cpl]}),
        info_umum={"tanggal_dokumen": "12 November 2026", "rumpun_mk": "Data Science", "dosen_pengampu": "Dosen A",
                   "deskripsi_mk": teks, "tanggal_disetujui": "13 November 2026", "tanggal_divalidasi": "14 November 2026",
                   "dosen_koordinator": "Dosen A", "nama_kaprodi": "Kaprodi", "nama_biro_pjm": "BPM",
                   "level_ai": "Assisted AI", "deskripsi_ai": teks},
        cpmk_data={i: {"cpl_kode": cpl[i - 1]["kode"], "deskripsi": teks} for i in range(1, 6)},
        pertemuan_data={m: {"sub_cpmk_desc": teks, "cpmk_ref": ["CPMK-1"], "bloom": ["C3"], "materi": materi,
                            "metode": ["SGD"], "bentuk": ["EL-1"], "bentuk_asesmen": "Kuis", "indikator": teks}
                        for m in range(1, 17)},
        referensi_data=[{"sitasi": "Penulis (2024). Judul. Penerbit."}],
        komponen_data={i: {k: (v if i == 1 else 0) for k, v in d.BOBOT_KATEGORI.items()} for i in range(1, 6)},
        bobot_kategori=d.BOBOT_KATEGORI,
    )


def test_build_docx_rps_lengkap_dengan_materi_tempelan_word():
    # Kasus laporan: materi pertemuan berisi \x0b (baris baru hasil tempel dari Word)
    import zipfile
    buf = d.build_docx(**_data_contoh("1. Pengantar\x0b2. Konsep dasar\x0c3. Latihan\x01"))
    xml = zipfile.ZipFile(buf).read("word/document.xml").decode("utf-8")
    assert "1. Pengantar" in xml and "2. Konsep dasar" in xml and "3. Latihan" in xml
