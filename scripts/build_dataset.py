"""Generate data/TobaLens_Dataset.xlsx with openpyxl.

All numbers are sourced strictly from the official/provided dataset specification.
Missing cells are left empty and highlighted in yellow.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


HEADER_FILL = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
YELLOW_FILL = PatternFill(start_color="FFF2B2", end_color="FFF2B2", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="1F2617")
BODY_FONT = Font(name="Calibri", size=11, color="1F2617")
TITLE_FONT = Font(name="Calibri", size=13, bold=True, color="1F2617")
THIN_SIDE = Side(border_style="thin", color="BFBFBF")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def style_table(ws, header_row: int, max_row: int, max_col: int) -> None:
    """Apply consistent header fill, borders, alignment, and freeze panes."""
    for col in range(1, max_col + 1):
        cell = ws.cell(row=header_row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER

    for row in range(header_row + 1, max_row + 1):
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            if cell.alignment.horizontal is None:
                cell.alignment = Alignment(vertical="center", wrap_text=True)

    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def auto_fit_columns(ws, max_width: int = 48, min_width: int = 12) -> None:
    """Adjust column widths based on cell content with sensible bounds."""
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        lengths = []
        for cell in col:
            val = str(cell.value or "")
            # Ignore long URLs when estimating ideal width
            if val.startswith("http"):
                lengths.append(36)
            else:
                lengths.append(max((len(line) for line in val.splitlines()), default=0))
        width = max(min_width, min(max(lengths, default=min_width) + 4, max_width))
        ws.column_dimensions[col_letter].width = width


def build_wisnus_kab(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet(title="Wisnus_Kab")
    headers = [
        "kabupaten",
        "tahun",
        "periode",
        "jenis_wisatawan",
        "jumlah_perjalanan",
        "sumber_asli",
        "sumber_perantara",
        "status_verifikasi",
        "tanggal_akses",
    ]
    ws.append(headers)

    sumber_asli = (
        "Kemenpar Direktori Statistik (tabel DPSP Danau Toba, Jan-Mei 2025): "
        "https://www.kemenpar.go.id/direktori-statistik/"
        "jumlah-perjalanan-wisatawan-nusantara-menurut-tujuan-kabupatenkota-di-kawasan-dpsp-danau-toba-bulan-januari-mei-tahun-2025"
    )
    sumber_perantara = (
        "https://goodstats.id/article/"
        "kunjungan-wisatawan-ke-kawasan-danau-toba-naik-drastis-di-2025-ini-rinciannya-sTH1g"
    )
    status = "Belum dicocokkan dengan tabel asli Kemenpar"
    tanggal_akses = "2 Desember 2026"

    raw_data = [
        ("Simalungun", 1093191, 1429272),
        ("Karo", 1009614, 1175648),
        ("Toba", 673587, 714542),
        ("Samosir", 366879, 472628),
        ("Dairi", 328557, 386945),
        ("Tapanuli Utara", 330361, 368194),
        ("Humbang Hasundutan", 211284, 237067),
        ("Pakpak Bharat", 51557, 67563),
    ]

    for kab, val_2024, val_2025 in raw_data:
        for tahun, val in [(2024, val_2024), (2025, val_2025)]:
            ws.append([
                kab,
                tahun,
                "Januari-Mei",
                "Nusantara",
                val,
                sumber_asli,
                sumber_perantara,
                status,
                tanggal_akses,
            ])

    style_table(ws, header_row=1, max_row=ws.max_row, max_col=len(headers))
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=2).alignment = Alignment(horizontal="center", vertical="center")
        num_cell = ws.cell(row=row, column=5)
        num_cell.number_format = "#,##0"
        num_cell.alignment = Alignment(horizontal="right", vertical="center")

    auto_fit_columns(ws)


def build_wisman_sumut(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet(title="Wisman_Sumut")
    headers = [
        "tahun",
        "bulan",
        "bulan_ke",
        "jumlah_wisman",
        "perubahan_resmi_mtm",
        "sumber",
        "status_verifikasi",
        "tanggal_akses",
    ]
    ws.append(headers)

    sumber_bps = "BPS Provinsi Sumatera Utara, rilis wisman bulanan 2026"
    rows = [
        (2026, "Januari", 1, 22583, -0.0407, sumber_bps, "Angka dari judul rilis resmi BPS Sumut", "2 Desember 2026"),
        (2026, "Februari", 2, 24851, 0.1004, sumber_bps, "Angka dari judul rilis resmi BPS Sumut", "2 Desember 2026"),
        (2026, "Maret", 3, 24600, -0.0101, sumber_bps, "Angka dari judul rilis resmi BPS Sumut", "2 Desember 2026"),
        (2026, "April", 4, 24815, 0.0087, sumber_bps, "Angka dari judul rilis resmi BPS Sumut", "2 Desember 2026"),
        (2026, "Mei", 5, 28124, 0.1333, sumber_bps, "Angka dari judul rilis resmi BPS Sumut", "2 Desember 2026"),
        (2026, "Juni", 6, 23129, -0.1776, sumber_bps, "Angka dari judul rilis resmi BPS Sumut", "2 Desember 2026"),
        (2026, "Juli", 7, 28334, 0.2250, sumber_bps, "Angka dari judul rilis resmi BPS Sumut", "2 Desember 2026"),
        (2026, "Agustus", 8, None, None, sumber_bps, "Kosong — belum diisi dari rilis resmi Agustus 2026", ""),
        (2026, "September", 9, 25558, -0.1847, sumber_bps, "Angka dari judul rilis resmi BPS Sumut", "2 Desember 2026"),
    ]

    for row in rows:
        ws.append(list(row))

    style_table(ws, header_row=1, max_row=ws.max_row, max_col=len(headers))
    for row_idx in range(2, ws.max_row + 1):
        ws.cell(row=row_idx, column=1).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=row_idx, column=3).alignment = Alignment(horizontal="center", vertical="center")

        wisman_cell = ws.cell(row=row_idx, column=4)
        wisman_cell.number_format = "#,##0"
        wisman_cell.alignment = Alignment(horizontal="right", vertical="center")

        mtm_cell = ws.cell(row=row_idx, column=5)
        mtm_cell.number_format = "+0.00%;-0.00%;0.00%"
        mtm_cell.alignment = Alignment(horizontal="right", vertical="center")

        if wisman_cell.value is None:
            wisman_cell.fill = YELLOW_FILL
            mtm_cell.fill = YELLOW_FILL

    auto_fit_columns(ws)


def build_dalam_angka(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet(title="Dalam_Angka")
    headers = [
        "kabupaten",
        "tahun",
        "jenis_wisatawan",
        "jumlah_kunjungan",
        "tabel_dan_halaman",
        "sumber_publikasi",
        "tanggal_akses",
    ]
    ws.append(headers)

    kabupaten_sources = [
        ("Simalungun", "Simalungun Dalam Angka 2026 - https://simalungunkab.bps.go.id/en/publication/2026/02/27/f3b4e09568c0a8206aaa883a/simalungun-regency-in-figures-2026.html"),
        ("Karo", "Karo Dalam Angka 2025 - https://karokab.bps.go.id/en/publication/2025/02/28/c5bba62b056e5cf7069341da/karo-regency-in-figures-2025.html"),
        ("Toba", "Toba Dalam Angka 2026 - https://tobakab.bps.go.id/en/publication/2026/02/27/3515766f049da58dc8f43c2b/kabupaten-toba-dalam-angka-2026.html"),
        ("Samosir", "Samosir Dalam Angka 2026 - https://samosirkab.bps.go.id/id/publication/2026/02/27/507c1c93add59fdf82c779e9/kabupaten-samosir-dalam-angka-2026.html"),
        ("Dairi", "Cari di situs BPS Kabupaten Dairi (Dalam Angka terbaru)"),
        ("Tapanuli Utara", "Statistik Daerah Tapanuli Utara 2025 - https://tapanuliutarakab.bps.go.id/en/publication/2025/09/23/b1df5833cbb0dce7ea8aa674/statistik-daerah-kabupaten-tapanuli-utara-2025.html"),
        ("Humbang Hasundutan", "Cari di situs BPS Kabupaten Humbang Hasundutan (Dalam Angka terbaru)"),
        ("Pakpak Bharat", "Cari di situs BPS Kabupaten Pakpak Bharat (Dalam Angka terbaru)"),
    ]

    for kab, sumber in kabupaten_sources:
        for tahun in range(2019, 2026):
            ws.append([
                kab,
                tahun,
                "Total (isi: nusantara/mancanegara jika dipisah)",
                None,
                None,
                sumber,
                None,
            ])

    style_table(ws, header_row=1, max_row=ws.max_row, max_col=len(headers))
    for row_idx in range(2, ws.max_row + 1):
        ws.cell(row=row_idx, column=2).alignment = Alignment(horizontal="center", vertical="center")
        kunjungan_cell = ws.cell(row=row_idx, column=4)
        kunjungan_cell.number_format = "#,##0"
        kunjungan_cell.fill = YELLOW_FILL

    auto_fit_columns(ws)


def build_petunjuk(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet(title="Petunjuk")
    ws.append(["TobaLens - Dataset Kunjungan Wisata Kawasan Danau Toba"])
    ws["A1"].font = TITLE_FONT
    ws.append(["AI & Coding Dashboard Challenge, Festival & Expo Sains Data Nasional 2026 (Subtema Pariwisata dan Budaya)"])
    ws.append([])

    headers = ["Topik", "Keterangan"]
    ws.append(headers)
    header_row = ws.max_row

    notes = [
        ("Wisnus_Kab", "Data mentah perjalanan wisatawan nusantara per kabupaten di Kawasan Danau Toba, periode Januari-Mei 2024 dan 2025 (16 baris)."),
        ("Wisman_Sumut", "Data kunjungan wisatawan mancanegara tingkat Provinsi Sumatera Utara per bulan tahun 2026 (Januari-September, Agustus kosong)."),
        ("Dalam_Angka", "Kerangka isian data tahunan 2019-2025 untuk 8 kabupaten dari publikasi BPS Dalam Angka (belum terisi)."),
        ("Keterangan Warna", "Sel kuning menandakan data belum tersedia/belum diisi dari sumber resmi dan tidak boleh diisi dengan angka perkiraan."),
        ("Satuan Wisnus", "Satuannya adalah jumlah perjalanan wisatawan nusantara, bukan jumlah orang unik. Karo dan Simalungun berada di kawasan penyangga, tidak seluruhnya di tepi danau."),
        ("Cakupan Periode Wisnus", "Periode data wisnus hanya Januari-Mei (2024 dan 2025), belum tersedia deret bulanan per kabupaten."),
        ("Cakupan Wilayah Wisman", "Data wisman adalah tingkat Provinsi Sumatera Utara, bukan khusus Kabupaten Toba atau kawasan Danau Toba. Tidak boleh digabung langsung dengan angka wisnus kabupaten."),
        ("Wisman Agustus 2026", "Bulan Agustus 2026 sengaja dikosongkan (sel kuning) karena belum diperoleh dari rilis resmi BPS Sumut edisi Agustus 2026."),
        ("Integritas Data", "Tidak ada angka yang berasal dari perkiraan, interpolasi, atau pembulatan buatan."),
    ]
    for topic, desc in notes:
        ws.append([topic, desc])

    style_table(ws, header_row=header_row, max_row=ws.max_row, max_col=2)
    auto_fit_columns(ws, max_width=85, min_width=22)


def build_sumber(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet(title="Sumber")
    headers = [
        "id",
        "nama_sumber",
        "penerbit",
        "tautan",
        "jenis",
        "status_akses_saat_dikumpulkan",
        "tanggal_akses",
    ]
    ws.append(headers)

    sources = [
        ("S1", "Jumlah perjalanan wisnus menurut tujuan kab/kota kawasan DPSP Danau Toba, Jan-Mei 2025", "Kementerian Pariwisata", "https://www.kemenpar.go.id/direktori-statistik/jumlah-perjalanan-wisatawan-nusantara-menurut-tujuan-kabupatenkota-di-kawasan-dpsp-danau-toba-bulan-januari-mei-tahun-2025", "Primer", "Halaman terbuka, tabel dimuat JavaScript. Perlu cek manual.", "2 Desember 2026"),
        ("S2", "Kunjungan Wisatawan Nusantara ke Kawasan Danau Toba Naik pada 2025", "GoodStats", "https://goodstats.id/article/kunjungan-wisatawan-ke-kawasan-danau-toba-naik-drastis-di-2025-ini-rinciannya-sTH1g", "Sekunder (mengutip S1)", "Terbuka. Sumber angka di sheet Wisnus_Kab.", "2 Desember 2026"),
        ("S3", "Rilis wisman Sumut Juni 2026 (memuat daftar rilis Jan-Sep 2026)", "BPS Provinsi Sumatera Utara", "https://sumut.bps.go.id/en/pressrelease/2026/08/03/169515/the-number-of-foreign-tourists-visiting-sumatera-utara-province-in-june-2026-reached-23-129-visits--down-17-76-percent-from-the-previous-month.html", "Primer", "Terbuka. Sumber angka di sheet Wisman_Sumut.", "2 Desember 2026"),
        ("S4", "Rilis wisman Sumut Februari 2026", "BPS Provinsi Sumatera Utara", "https://sumut.bps.go.id/id/pressrelease/2026/04/01/1422/jumlah-kunjungan-wisman-ke-provinsi-sumatera-utara-pada-februari-2026-sebanyak-24-851-kunjungan-atau-naik-10-04-persen-dibandingkan-bulan-sebelumnya.html", "Primer", "Diblokir saat dibuka otomatis. Cek manual.", "2 Desember 2026"),
        ("S5", "Wisman Sumut menurut pintu masuk (tabel)", "BPS Provinsi Sumatera Utara", "https://sumut.bps.go.id/en/statistics-table/2/MjYxIzI=/wisatawan-mancanegara-yang-datang-ke-sumatera-utara-menurut-pintu-masuk-orang-.html", "Primer", "Diblokir saat dibuka otomatis. Cek manual.", "2 Desember 2026"),
        ("S6", "Toba Dalam Angka 2026", "BPS Kabupaten Toba", "https://tobakab.bps.go.id/en/publication/2026/02/27/3515766f049da58dc8f43c2b/kabupaten-toba-dalam-angka-2026.html", "Primer", "Halaman katalog terbuka. Tabel ada di PDF, belum dibuka.", "2 Desember 2026"),
        ("S7", "Samosir Dalam Angka 2026", "BPS Kabupaten Samosir", "https://samosirkab.bps.go.id/id/publication/2026/02/27/507c1c93add59fdf82c779e9/kabupaten-samosir-dalam-angka-2026.html", "Primer", "Diblokir saat dibuka otomatis. Cek manual.", "2 Desember 2026"),
        ("S8", "Simalungun Dalam Angka 2026", "BPS Kabupaten Simalungun", "https://simalungunkab.bps.go.id/en/publication/2026/02/27/f3b4e09568c0a8206aaa883a/simalungun-regency-in-figures-2026.html", "Primer", "Halaman katalog terlihat. PDF belum dibuka.", "2 Desember 2026"),
        ("S9", "Karo Dalam Angka 2025", "BPS Kabupaten Karo", "https://karokab.bps.go.id/en/publication/2025/02/28/c5bba62b056e5cf7069341da/karo-regency-in-figures-2025.html", "Primer", "Halaman katalog terlihat. PDF belum dibuka.", "2 Desember 2026"),
        ("S10", "Statistik Daerah Kabupaten Tapanuli Utara 2025", "BPS Kabupaten Tapanuli Utara", "https://tapanuliutarakab.bps.go.id/en/publication/2025/09/23/b1df5833cbb0dce7ea8aa674/statistik-daerah-kabupaten-tapanuli-utara-2025.html", "Primer", "Halaman katalog terlihat. PDF belum dibuka.", "2 Desember 2026"),
    ]
    for src in sources:
        ws.append(list(src))

    style_table(ws, header_row=1, max_row=ws.max_row, max_col=len(headers))
    for row_idx in range(2, ws.max_row + 1):
        ws.cell(row=row_idx, column=1).alignment = Alignment(horizontal="center", vertical="center")

    auto_fit_columns(ws)


def main() -> None:
    out_path = Path(__file__).resolve().parent.parent / "data" / "TobaLens_Dataset.xlsx"
    out_path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    # Remove default sheet after creating ours
    default_ws = wb.active

    build_wisnus_kab(wb)
    build_wisman_sumut(wb)
    build_dalam_angka(wb)
    build_petunjuk(wb)
    build_sumber(wb)

    wb.remove(default_ws)
    wb.save(out_path)
    print(f"Dataset saved to {out_path}")


if __name__ == "__main__":
    main()
