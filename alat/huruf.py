"""Membuat berkas huruf kecil untuk website dan tabel lebar huruf untuk slide.

Pakai: python3 alat/huruf.py GELASIO.ttf FOLDER_LIBERATION ARCHIVO.woff2
Slide memakai Georgia dan Arial. Lebar Gelasio sama dengan Georgia, dan Liberation Sans sama dengan Arial,
jadi pratinjau di website tetap mirip PowerPoint di perangkat yang tidak punya kedua huruf itu.
Nama di dalam berkasnya diganti karena lisensi OFL tidak membolehkan versi ubahan memakai nama aslinya.
"""
import sys
from pathlib import Path
from fontTools import subset
from fontTools.ttLib import TTFont
from fontTools.varLib import instancer

AKAR = Path(__file__).resolve().parent.parent
LATIN = [*range(0x20, 0x7F), *range(0xA0, 0x180), 0x2013, 0x2014, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2026, 0x2212]


def kecilkan(asal, tujuan, nama, huruf=LATIN, fitur=('kern', 'liga', 'tnum', 'lnum', 'mark', 'mkmk'), sumbu=None):
    f = TTFont(asal)
    o = subset.Options(); o.flavor = 'woff2'; o.layout_features = list(fitur); o.name_IDs = ['*']; o.notdef_outline = True; o.hinting = False
    s = subset.Subsetter(o); s.populate(unicodes=huruf); s.subset(f)
    if sumbu: f = instancer.instantiateVariableFont(f, sumbu)
    for r in list(f['name'].names):
        if r.nameID in (1, 3, 4, 6, 16, 18, 21, 25): r.string = nama.replace(' ', '') if r.nameID in (6, 25) else nama
    f.flavor = 'woff2'; f.save(AKAR / 'assets/fonts' / tujuan)
    print(tujuan, (AKAR / 'assets/fonts' / tujuan).stat().st_size)


def lebar(berkas):
    f = TTFont(berkas) if not isinstance(berkas, TTFont) else berkas; peta, m, u = f.getBestCmap(), f['hmtx'], f['head'].unitsPerEm
    return [round(m[peta[c]][0] / u * 1000) if c in peta else 507 for c in range(0x20, 0x180)]


if __name__ == '__main__':
    gelasio, liberation, archivo = map(Path, sys.argv[1:4])
    kecilkan(gelasio, 'judul.woff2', 'Rekap Judul', sumbu={'wght': 400})
    kecilkan(liberation / 'LiberationSans-Regular.ttf', 'isi-biasa.woff2', 'Rekap Isi')
    kecilkan(liberation / 'LiberationSans-Bold.ttf', 'isi-tebal.woff2', 'Rekap Isi Tebal')
    kecilkan(archivo, 'archivo.woff2', 'Rekap Archivo', sumbu={'wght': (400, 700), 'wdth': 100})
    isi = '// Lebar huruf Arial dan Georgia (diambil dari Liberation Sans dan Gelasio, yang lebarnya sama), per seribu ukuran huruf, mulai dari spasi. Dibuat oleh alat/huruf.py\n'
    isi += f"export const BIASA = {lebar(liberation / 'LiberationSans-Regular.ttf')};\nexport const TEBAL = {lebar(liberation / 'LiberationSans-Bold.ttf')};\nexport const SERIF = {lebar(gelasio)};\n".replace(', ', ',')
    (AKAR / 'js/lebar.js').write_text(isi)
