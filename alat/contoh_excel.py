"""Membuat berkas Excel contoh dan templat kosong, dalam bahasa Indonesia dan Inggris.

Pakai: python3 alat/contoh_excel.py   (butuh Node.js dan openpyxl)
Isinya diambil dari js/contoh.js, jadi sama persis dengan data contoh di website.
"""
import json
import subprocess
from datetime import datetime, timedelta, timezone
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

AKAR = Path(__file__).resolve().parent.parent
KEPALA, ISI = Font(name='Calibri', size=11, bold=True, color='FFFFFF'), Font(name='Calibri', size=11)
HIJAU, RATA = PatternFill('solid', fgColor='1B7F4B'), Alignment(vertical='center')

BAHASA = {
    'id': {
        'contoh': 'contoh-penjualan-toko.xlsx', 'templat': 'templat-penjualan.xlsx', 'lembar': ('Penjualan', 'Target', 'Petunjuk'), 'judul': 'Contoh data penjualan', 'pembuat': 'Rekap Penjualan',
        'petunjuk': [
            ('Cara mengisi', None),
            ('Tanggal', 'Wajib. Tulis sebagai tanggal, misalnya 28/11/2026.'),
            ('Total', 'Wajib. Nilai rupiah satu baris. Boleh dikosongkan kalau kolom Jumlah dan Harga terisi semua dan kolom Total dihapus.'),
            ('Cabang', 'Boleh kosong. Dipakai untuk slide peringkat cabang.'),
            ('Kategori', 'Boleh kosong. Dipakai untuk slide kategori.'),
            ('No Transaksi', 'Boleh kosong. Barang dalam satu struk memakai nomor yang sama, supaya dihitung satu transaksi.'),
            ('Produk, Jumlah, Harga', 'Boleh kosong. Melengkapi temuan otomatis.'),
            ('Lembar Target', 'Boleh dihapus. Satu baris untuk satu cabang di satu bulan. Kolom Bulan diisi tanggal 1, misalnya 01/11/2026.'),
            ('Setelah selesai', 'Simpan, lalu unggah di https://ghozi-abdullah.github.io/portfolio-ghozi-abdullah/rekap-penjualan/'),
        ],
        'baris': [['TC000001', datetime(2026, 11, 28), 'Bandung', 'Dapur', 'Wajan anti lengket 28 cm', 1, 189000, 189000], ['TC000001', datetime(2026, 11, 28), 'Bandung', 'Lampu', 'Bohlam LED isi 3', 2, 69000, 138000], ['TC000002', datetime(2026, 11, 28), 'Medan', 'Kamar tidur', 'Seprai katun 160x200', 1, 249000, 249000]],
    },
    'en': {
        'contoh': 'sample-store-sales.xlsx', 'templat': 'sales-template.xlsx', 'lembar': ('Sales', 'Target', 'How to fill in'), 'judul': 'Sample sales data', 'pembuat': 'Rekap Penjualan',
        'petunjuk': [
            ('How to fill in', None),
            ('Date', 'Required. Enter it as a date, for example 28/11/2026.'),
            ('Total', 'Required. The rupiah value of the row. You can delete this column if Quantity and Price are filled in for every row.'),
            ('Branch', 'Optional. Used for the branch ranking slide.'),
            ('Category', 'Optional. Used for the category slide.'),
            ('Transaction No', 'Optional. Items on one receipt share one number, so they count as one transaction.'),
            ('Product, Quantity, Price', 'Optional. They add detail to the automatic findings.'),
            ('Target sheet', 'You can delete it. One row per branch per month. Enter the first day of the month, for example 01/11/2026.'),
            ('When you are done', 'Save the file, then upload it at https://ghozi-abdullah.github.io/portfolio-ghozi-abdullah/rekap-penjualan/?lang=en'),
        ],
        'baris': [['TC000001', datetime(2026, 11, 28), 'Bandung', 'Kitchen', 'Nonstick pan 28 cm', 1, 189000, 189000], ['TC000001', datetime(2026, 11, 28), 'Bandung', 'Lighting', '3-pack LED bulbs', 2, 69000, 138000], ['TC000002', datetime(2026, 11, 28), 'Medan', 'Bedroom', 'Cotton sheet 160x200', 1, 249000, 249000]],
    },
}
LEBAR, LEBAR_TARGET = (15, 13, 18, 16, 32, 10, 13, 14), (14, 18, 16)
tanggal = lambda ms: (datetime(1970, 1, 1, tzinfo=timezone.utc) + timedelta(milliseconds=ms)).replace(tzinfo=None)


def lembar(buku, nama, kepala, baris, lebar, bentuk):
    l = buku.create_sheet(nama)
    for i, n in enumerate(lebar, 1): l.column_dimensions[get_column_letter(i)].width = n
    l.freeze_panes = 'A2'; l.row_dimensions[1].height = 22
    def sel(v, i):
        c = WriteOnlyCell(l, value=v); c.font = ISI
        if i in bentuk: c.number_format = bentuk[i]
        return c
    k = []
    for v in kepala:
        c = WriteOnlyCell(l, value=v); c.font, c.fill, c.alignment = KEPALA, HIJAU, RATA; k.append(c)
    l.append(k)
    for r in baris: l.append([sel(v, i) for i, v in enumerate(r)])
    l.auto_filter.ref = f'A1:{get_column_letter(len(kepala))}{len(baris) + 1}'


def simpan(b, nama, data, templat):
    buku = Workbook(write_only=True); buku.properties.title, buku.properties.creator = b['judul'], b['pembuat']
    baris = b['baris'] if templat else [[r[0], tanggal(r[1]), *r[2:]] for r in data['baris']]
    target = [[datetime(2026, 11, 1), 'Bandung', 40500000], [datetime(2026, 11, 1), 'Medan', 22500000]] if templat else [[tanggal(r[0]), *r[1:]] for r in data['target']['baris']]
    lembar(buku, b['lembar'][0], data['kepala'], baris, LEBAR, {1: 'dd/mm/yyyy', 6: '#,##0', 7: '#,##0'})
    lembar(buku, b['lembar'][1], data['target']['kepala'], target, LEBAR_TARGET, {0: 'mmm yyyy', 2: '#,##0'})
    p = buku.create_sheet(b['lembar'][2]); p.column_dimensions['A'].width, p.column_dimensions['B'].width = 28, 96
    for a, isi in b['petunjuk']:
        x = WriteOnlyCell(p, value=a); x.font = Font(name='Calibri', size=16 if isi is None else 11, bold=True); x.alignment = Alignment(vertical='top')
        y = WriteOnlyCell(p, value=isi); y.font = ISI; y.alignment = Alignment(wrap_text=True, vertical='top'); p.append([x, y])
    buku.save(AKAR / 'contoh' / nama); print(nama, (AKAR / 'contoh' / nama).stat().st_size)


if __name__ == '__main__':
    for kode, b in BAHASA.items():
        data = json.loads(subprocess.run(['node', '--input-type=module', '-e', f"import {{ buatContoh }} from '{(AKAR / 'js/contoh.js').as_uri()}'; process.stdout.write(JSON.stringify(buatContoh('{kode}')))"], capture_output=True, text=True, check=True).stdout)
        simpan(b, b['contoh'], data, False); simpan(b, b['templat'], data, True)
