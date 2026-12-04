"""
Analisis penelitian: Hubungan Kebiasaan Menonton Short-Form Video
dengan Konsentrasi Belajar Mahasiswa.

Urutan kolom pada file Excel:
A = Timestamp, B = Program Studi, C = Platform,
D-J = jawaban X1, X2, X3, Y1, Y2, Y3, Y4.
"""

from pathlib import Path
import importlib
import sys

try:
    pd = importlib.import_module("pandas")
except ModuleNotFoundError as error:
    if error.name != "pandas":
        raise
    sys.exit(
        "Dependensi pandas belum terpasang. Jalankan: "
        "python -m pip install pandas openpyxl scipy"
    )

try:
    spearmanr = importlib.import_module("scipy.stats").spearmanr
except ModuleNotFoundError as error:
    if error.name != "scipy":
        raise
    sys.exit(
        "Dependensi scipy belum terpasang. Jalankan: "
        "python -m pip install pandas openpyxl scipy"
    )

ROOT = Path(__file__).resolve().parents[1]
FILE_DATA = ROOT / "data_responden.xlsx"

# Pengkodean jawaban sesuai lembar pengolahan data penelitian.
SKALA_X = {
    "sangat jarang": 1,
    "jarang": 2,
    "netral": 3,
    "sering": 4,
    "sangat sering": 5,
}

SKALA_Y1 = {
    "tidak bisa (ter distract)": 1,
    "tidak bisa (terdistract)": 1,
    "tidak bisa": 1,
    "susah": 2,
    "lumayan": 3,
    "selalu": 4,
}

SKALA_Y2 = {
    "sangat susah": 1,
    "susah": 2,
    "lumayan": 3,
    "selalu": 4,
}

SKALA_Y4 = {
    "tidak bisa fokus": 1,
    "tidak bisa fokus ( ter distract)": 1,
    "susah untuk fokus": 2,
    "lumayan": 3,
    "mampu": 4,
}


def normalisasi(teks):
    """Menyeragamkan huruf dan spasi jawaban."""
    return " ".join(str(teks).strip().lower().split())


def ubah_ke_angka(kolom, kamus, nama_variabel):
    """Mengubah jawaban kategori menjadi skor numerik."""
    hasil = kolom.map(
        lambda nilai: float("nan")
        if pd.isna(nilai)
        else kamus.get(normalisasi(nilai))
    )

    tidak_dikenal = sorted(
        kolom[kolom.notna() & hasil.isna()].astype(str).unique().tolist()
    )

    if tidak_dikenal:
        raise ValueError(
            f"Ada jawaban {nama_variabel} yang belum memiliki kode: "
            f"{tidak_dikenal}. Periksa ejaan kategori di file Excel."
        )

    return hasil.astype(float)


def cronbach_alpha(data):
    """Menghitung Cronbach's Alpha untuk sejumlah item."""
    jumlah_item = data.shape[1]
    varians_item = data.var(axis=0, ddof=1).sum()
    varians_total = data.sum(axis=1).var(ddof=1)

    if jumlah_item < 2 or varians_total == 0:
        return float("nan")

    return (jumlah_item / (jumlah_item - 1)) * (
        1 - varians_item / varians_total
    )


def daftar_pencilan_iqr(skor):
    """Mengembalikan nomor responden di luar batas IQR."""
    q1 = skor.quantile(0.25)
    q3 = skor.quantile(0.75)
    iqr = q3 - q1
    batas_bawah = q1 - 1.5 * iqr
    batas_atas = q3 + 1.5 * iqr

    # Nomor responden dimulai dari 1 mengikuti urutan baris data.
    nomor = (skor.index[ (skor < batas_bawah) | (skor > batas_atas) ] + 1)
    return nomor.tolist(), batas_bawah, batas_atas


def main():
    if not FILE_DATA.exists():
        sys.exit(
            "File data_responden.xlsx tidak ditemukan. "
            "Pastikan file berada di folder utama repository."
        )

    raw = pd.read_excel(FILE_DATA)

    if len(raw.columns) < 10:
        sys.exit(
            "Format Excel tidak sesuai. Diperlukan 3 kolom identitas "
            "diikuti 7 kolom pertanyaan (X1-X3 dan Y1-Y4)."
        )

    if len(raw) != 54:
        print(
            f"PERINGATAN: jumlah baris data adalah {len(raw)}, "
            "sedangkan pengolahan sebelumnya menggunakan 54 responden."
        )

    # Mengambil tujuh kolom pertanyaan D-J sesuai urutan kuesioner.
    jawaban = raw.iloc[:, 3:10].copy()
    jawaban.columns = ["X1", "X2", "X3", "Y1", "Y2", "Y3", "Y4"]

    # Konversi kategori ke skor.
    data = pd.DataFrame(index=jawaban.index)
    for nama in ["X1", "X2", "X3"]:
        data[nama] = ubah_ke_angka(jawaban[nama], SKALA_X, nama)

    data["Y1"] = ubah_ke_angka(jawaban["Y1"], SKALA_Y1, "Y1")
    data["Y2"] = ubah_ke_angka(jawaban["Y2"], SKALA_Y2, "Y2")
    skala_y3 = {
        "tidak pernah": 1,
        "jarang": 2,
        "netral": 3,
        "sering": 4,
        "sangat sering": 5,
    }
    data["Y3"] = ubah_ke_angka(jawaban["Y3"], skala_y3, "Y3")
    data["Y4"] = ubah_ke_angka(jawaban["Y4"], SKALA_Y4, "Y4")

    # Reverse coding Y3: skor tinggi berarti konsentrasi lebih baik.
    data["Y3_Balik"] = 6 - data["Y3"]

    variabel_x = ["X1", "X2", "X3"]
    variabel_y = ["Y1", "Y2", "Y3_Balik", "Y4"]

    print("\n=== JUMLAH RESPONDEN ===")
    print(f"Jumlah data: {len(data)}")

    print("\n=== STATISTIK DESKRIPTIF ===")
    deskriptif = data[variabel_x + variabel_y].agg(
        ["mean", "min", "max", "std"]
    ).T
    deskriptif.columns = ["Mean", "Minimum", "Maksimum", "Standar Deviasi"]
    print(deskriptif.round(3).to_string())

    print("\n=== KORELASI SPEARMAN ===")
    hasil_korelasi = []
    for x in variabel_x:
        for y in variabel_y:
            r_s, p_value = spearmanr(data[x], data[y], nan_policy="omit")
            hasil_korelasi.append(
                {"Pasangan": f"{x}-{y}", "r_s": r_s, "p_value": p_value}
            )

    korelasi = pd.DataFrame(hasil_korelasi)
    jumlah_uji = len(korelasi)
    korelasi["p_Bonferroni"] = (
        korelasi["p_value"] * jumlah_uji
    ).clip(upper=1)

    print(korelasi.round(4).to_string(index=False))
    print(
        f"Catatan: dilakukan {jumlah_uji} pengujian. "
        f"Batas Bonferroni = {0.05 / jumlah_uji:.5f}."
    )

    print("\n=== RELIABILITAS CRONBACH'S ALPHA ===")
    alpha = cronbach_alpha(data[variabel_y].dropna())
    print(f"Cronbach's Alpha = {alpha:.6f}")

    print("\n=== IDENTIFIKASI PENCILAN METODE IQR ===")
    # Skor komposit X dan Y dihitung sebagai rata-rata item masing-masing.
    skor_x = data[variabel_x].mean(axis=1)
    skor_y = data[variabel_y].mean(axis=1)

    pencilan_x, bawah_x, atas_x = daftar_pencilan_iqr(skor_x)
    pencilan_y, bawah_y, atas_y = daftar_pencilan_iqr(skor_y)

    print(
        f"Skor komposit X: batas [{bawah_x:.3f}, {atas_x:.3f}], "
        f"nomor responden pencilan = {pencilan_x}"
    )
    print(
        f"Skor komposit Y: batas [{bawah_y:.3f}, {atas_y:.3f}], "
        f"nomor responden pencilan = {pencilan_y}"
    )
    print("Pencilan ditandai untuk diperiksa, bukan otomatis dihapus.")

    print("\n=== DISTRIBUSI PLATFORM ===")
    if raw.shape[1] >= 3:
        distribusi = raw.iloc[:, 2].value_counts(dropna=False)
        persentase = raw.iloc[:, 2].value_counts(
            normalize=True, dropna=False
        ) * 100
        tabel_platform = pd.DataFrame(
            {"Jumlah": distribusi, "Persentase (%)": persentase}
        )
        print(tabel_platform.round(1).to_string())

    print("\nAnalisis selesai.")


if __name__ == "__main__":
    main()

