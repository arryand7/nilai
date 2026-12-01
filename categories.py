"""
Konfigurasi kategori tryout. Tiap kategori menghasilkan satu halaman dashboard
(<output>) dan muncul sebagai pilihan di halaman awal (index.html).

Menambah kategori baru: tambahkan satu entri di CATEGORIES + taruh file .xlsx
di folder `data_dir`-nya. Field:
  key         id unik (dipakai di log)
  label       nama tampil di halaman pilihan & judul dashboard
  description teks singkat di kartu pilihan
  icon        emoji di kartu pilihan
  data_dir    folder berisi file .xlsx (relatif terhadap data_root)
  output      nama file HTML hasil generate
  unit_label  (opsional, default 'Mapel') sebutan mapel di tombol filter
  groups      urutan kelompok mapel (kolom kedua di `subjects`); jika hanya
              satu, tombol filter kelompok disembunyikan
  subjects    {NAMA KOLOM EXCEL (UPPERCASE): (nama baku mapel, kelompok)}
  scales      {'irt': (min, max), 'biasa': (min, max)}: label dan sumbu grafik
  zero_is_missing  (opsional) True jika nilai 0 berarti "tidak mengerjakan"
"""


def _subjects(entries):
    """entries: {nama baku: (kelompok, [alias kolom Excel, ...])} -> dict subjects."""
    out = {}
    for std, (group, aliases) in entries.items():
        for name in [std, *aliases]:
            out[name.upper()] = (std, group)
    return out


TKA_SUBJECTS = _subjects({
    'INDONESIA':         ('Wajib',   ['BAHASA INDONESIA']),
    'INGGRIS':           ('Wajib',   ['BAHASA INGGRIS']),
    'MATEMATIKA':        ('Wajib',   []),
    'MATEMATIKA-LANJUT': ('Pilihan', ['MATLANJUT', 'MATEMATIKA LANJUT']),
    'FISIKA':            ('Pilihan', []),
    'KIMIA':             ('Pilihan', []),
    'BIOLOGI':           ('Pilihan', []),
    'EKONOMI':           ('Pilihan', []),
    'GEOGRAFI':          ('Pilihan', []),
    'SOSIOLOGI':         ('Pilihan', []),
    'PPKN':              ('Pilihan', ['PENDIDIKAN PANCASILA', 'PENDIDIKAN']),
    'ARAB':              ('Pilihan', ['BAHASA ARAB']),
    'INGGRIS-LANJUT':    ('Pilihan', ['INGGRIS LANJUT', 'BAHASA INGGRIS LANJUT']),
})

# Kolom file Excel UTBK: PU, PPU, PBM, PK, LBI, LBE, PM (nama baku = singkatan itu).
UTBK_SUBJECTS = _subjects({
    'PU':  ('TPS', ['PENALARAN UMUM', 'PENALARAN-UMUM']),
    'PPU': ('TPS', ['PENGETAHUAN DAN PEMAHAMAN UMUM', 'PENGETAHUAN & PEMAHAMAN UMUM']),
    'PBM': ('TPS', ['PEMAHAMAN BACAAN DAN MENULIS', 'PEMAHAMAN BACAAN & MENULIS']),
    'PK':  ('TPS', ['PENGETAHUAN KUANTITATIF']),
    'LBI': ('Literasi', ['LITERASI INDONESIA', 'LITERASI BAHASA INDONESIA']),
    'LBE': ('Literasi', ['LITERASI INGGRIS', 'LITERASI BAHASA INGGRIS']),
    'PM':  ('Literasi', ['PENALARAN MATEMATIKA']),
})

CATEGORIES = [
    {
        'key': 'tka',
        'label': 'TKA',
        'description': 'Tryout Tes Kemampuan Akademik: mapel Wajib & Pilihan.',
        'icon': '📘',
        'data_dir': 'TKA',
        'output': 'tka.html',
        'groups': ['Wajib', 'Pilihan'],
        'subjects': TKA_SUBJECTS,
        'scales': {'irt': (0, 1000), 'biasa': (0, 100)},
    },
    {
        'key': 'utbk',
        'label': 'UTBK',
        'description': 'Tryout UTBK-SNBT: nilai per subtes.',
        'icon': '🎓',
        'data_dir': 'UTBK',
        'output': 'utbk.html',
        'groups': ['TPS', 'Literasi'],
        'unit_label': 'Subtes',
        'subjects': UTBK_SUBJECTS,
        'scales': {'irt': (200, 1000), 'biasa': (0, 100)},
        # Di file UTBK, subtes yang tidak dikerjakan ditulis 0 (IRT 0 mustahil), bukan dikosongkan
        'zero_is_missing': True,
    },
]
