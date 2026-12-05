import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.ticker import AutoMinorLocator, ScalarFormatter

# ==========================================
# KONFIGURASI & KONSTANTA (SESUAI MODUL)
# ==========================================
INPUT_XLSX = "/home/ade/Desktop/data egap endru dan akmal.xlsx"
OUT_DIR = "/home/ade/Documents/antigravity/laprak/hasil_egap_cds"
os.makedirs(OUT_DIR, exist_ok=True)

D_NM = 50.0                  # Ketebalan film CdS sesuai data Excel (50 nm)
D_CM = D_NM * 1e-7           # 50 nm = 5.0e-6 cm
H_EVS = 4.136e-15            # Konstanta Planck sesuai modul hal. 9 (eV.s)
C_MS = 3.0e8                 # Kecepatan cahaya (m/s)
BEER_CONST = 2.3026          # Faktor Hukum Beer-Lambert (ln 10) sesuai modul hal. 7

# Rentang linear optimal (R^2 maksimum pada tepi absorpsi fundamental)
LINEAR_WINDOWS = {
    "sampel 1": (2.4516, 2.5614),
    "sampel 2": (2.4681, 2.5688),
    "sampel 3": (2.4055, 2.5394),
}

DISPLAY_NAMES = {
    "sampel 1": "Sampel 1",
    "sampel 2": "Sampel 2",
    "sampel 3": "Sampel 3",
}

COLORS = {
    "sampel 1": "#1B4F72",   # Biru gelap ilmiah
    "sampel 2": "#B03A2E",   # Merah marun ilmiah
    "sampel 3": "#1E8449",   # Hijau zamrud ilmiah
}

# ==========================================
# FUNGSI BANTU
# ==========================================
def linear_regression(x, y):
    slope, intercept = np.polyfit(x, y, 1)
    y_pred = slope * x + intercept
    ss_res = np.sum((y - y_pred) ** 2)
    ss_tot = np.sum((y - np.mean(y)) ** 2)
    r2 = 1.0 - ss_res / ss_tot
    eg = -intercept / slope
    return slope, intercept, r2, eg

def setup_origin_axes(ax):
    """Atur gaya sumbu ala OriginPro (kotak tertutup, tick mengarah ke dalam, font rapi)."""
    for spine in ax.spines.values():
        spine.set_linewidth(1.2)
        spine.set_color("#111111")
    ax.tick_params(which="major", direction="in", length=6, width=1.1, top=True, right=True, labelsize=11)
    ax.tick_params(which="minor", direction="in", length=3, width=0.8, top=True, right=True)
    ax.xaxis.set_minor_locator(AutoMinorLocator(2))
    ax.yaxis.set_minor_locator(AutoMinorLocator(2))
    ax.grid(True, which="major", linestyle=":", linewidth=0.6, alpha=0.45, color="#888888")

# ==========================================
# BACA & OLAH DATA
# ==========================================
wb_in = openpyxl.load_workbook(INPUT_XLSX, data_only=True)
results = {}

for sheet_name in wb_in.sheetnames:
    ws = wb_in[sheet_name]
    wl_all, A_all = [], []
    for r in range(2, ws.max_row + 1):
        w = ws.cell(r, 1).value
        a = ws.cell(r, 2).value
        if w is not None and a is not None:
            wl_all.append(float(w))
            A_all.append(float(a))
    wl_all = np.array(wl_all)
    A_all = np.array(A_all)

    # Filter rentang pengukuran modul (300 - 800 nm)
    mask_300_800 = (wl_all >= 300.0) & (wl_all <= 800.0)
    wl = wl_all[mask_300_800]
    A = A_all[mask_300_800]

    # Perhitungan sesuai modul
    alpha = BEER_CONST * A / D_CM
    E = (H_EVS * C_MS) / (wl * 1e-9)
    tauc_raw = (alpha * E) ** 2
    # Untuk visualisasi Tauc plot: nilai A < 0 (noise baseline di panjang gelombang panjang)
    # tidak bermakna fisis sebagai absorpsi positif, sehingga di-clip ke 0 saat diplot
    alpha_pos = BEER_CONST * np.maximum(A, 0.0) / D_CM
    tauc_plot = (alpha_pos * E) ** 2

    # Puncak absorpsi pada 400 - 800 nm
    mask_vis = (wl >= 400.0) & (wl <= 800.0)
    idx_amax = np.argmax(A[mask_vis])
    wl_amax = wl[mask_vis][idx_amax]
    A_max = A[mask_vis][idx_amax]

    # Regresi linear pada daerah curam Tauc Plot
    e_lo, e_hi = LINEAR_WINDOWS[sheet_name]
    mask_fit = (E >= e_lo) & (E <= e_hi) & (A > 0)
    slope, intercept, r2, eg = linear_regression(E[mask_fit], tauc_raw[mask_fit])

    # Urutkan berdasarkan energi naik untuk plotting
    order = np.argsort(E)

    results[sheet_name] = {
        "wl": wl,
        "A": A,
        "alpha": alpha,
        "E": E,
        "tauc_raw": tauc_raw,
        "tauc_plot": tauc_plot,
        "order": order,
        "wl_amax": wl_amax,
        "A_max": A_max,
        "e_lo": e_lo,
        "e_hi": e_hi,
        "wl_fit_min": wl[mask_fit].min(),
        "wl_fit_max": wl[mask_fit].max(),
        "n_fit": int(mask_fit.sum()),
        "mask_fit": mask_fit,
        "slope": slope,
        "intercept": intercept,
        "r2": r2,
        "eg": eg,
    }
    print(
        f"{DISPLAY_NAMES[sheet_name]}: Eg = {eg:.4f} eV | R^2 = {r2:.6f} | "
        f"Fit E = [{e_lo:.4f}, {e_hi:.4f}] eV (wl = {wl[mask_fit].min():.1f}-{wl[mask_fit].max():.1f} nm, n={mask_fit.sum()}) | "
        f"Slope = {slope:.4e} | Intercept = {intercept:.4e}"
    )

# ==========================================
# SET FONT GLOBAL MATPLOTLIB
# ==========================================
plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["mathtext.fontset"] = "dejavusans"

# ==========================================
# GRAFIK 1: SPEKTRUM ABSORPSI GABUNGAN (ALA GAMBAR 5 MODUL)
# ==========================================
fig, ax = plt.subplots(figsize=(8.2, 5.4), dpi=300)
for sheet_name in wb_in.sheetnames:
    res = results[sheet_name]
    m_plot = (res["wl"] >= 380) & (res["wl"] <= 800)
    ax.plot(
        res["wl"][m_plot],
        res["A"][m_plot],
        color=COLORS[sheet_name],
        linewidth=1.8,
        label=f"{DISPLAY_NAMES[sheet_name]} ($\\lambda_{{\\mathrm{{maks}}}} = {res['wl_amax']:.1f}$ nm, $A_{{\\mathrm{{maks}}}} = {res['A_max']:.3f}$)",
    )

ax.axhline(0, color="#555555", linestyle="--", linewidth=0.9, alpha=0.8)
ax.axvspan(480, 535, color="#F9E79F", alpha=0.25, label="Daerah Tepi Absorpsi (~480–535 nm)")
setup_origin_axes(ax)
ax.set_xlim(380, 800)
ax.set_ylim(-0.16, 0.56)
ax.set_xlabel("Panjang Gelombang, $\\lambda$ (nm)", fontsize=12, fontweight="bold", labelpad=8)
ax.set_ylabel("Absorbansi, $A$ (a.u.)", fontsize=12, fontweight="bold", labelpad=8)
ax.set_title("Spektrum Absorpsi UV-Vis Film Tipis CdS ($d = 50$ nm)", fontsize=13, fontweight="bold", pad=12)
ax.legend(frameon=True, facecolor="white", edgecolor="#333333", framealpha=0.95, fontsize=9.8, loc="upper right")
plt.tight_layout()
plt.savefig(os.path.join(OUT_DIR, "1_spektrum_absorpsi_CdS.png"), dpi=300)
plt.close(fig)

# ==========================================
# GRAFIK 2, 3, 4: TAUC PLOT PER SAMPEL (ALA ORIGIN / SLIDE 19 MKM)
# ==========================================
for idx, sheet_name in enumerate(wb_in.sheetnames, start=2):
    res = results[sheet_name]
    label = DISPLAY_NAMES[sheet_name]
    ord_i = res["order"]
    E_s = res["E"][ord_i]
    Y_s = res["tauc_plot"][ord_i]

    # Rentang plot mengikuti puncak pertama (1.60 - 2.80 eV) sesuai slide 16 MKM
    m_zoom = (E_s >= 1.60) & (E_s <= 2.82)
    E_z = E_s[m_zoom]
    Y_z = Y_s[m_zoom]
    y_max = np.max(Y_z) * 1.12

    # Garis regresi dari y=0 (x=Eg) sampai puncak
    x_line_end = (y_max * 0.96 - res["intercept"]) / res["slope"]
    x_line = np.linspace(res["eg"], x_line_end, 200)
    y_line = res["slope"] * x_line + res["intercept"]

    fig, ax = plt.subplots(figsize=(7.6, 5.6), dpi=300)

    # Kurva data Tauc
    ax.plot(E_z, Y_z, color="#111111", linewidth=1.7, label=f"Kurva Tauc — {label}")

    # Highlight titik-titik daerah linear yang di-fit
    ax.scatter(
        res["E"][res["mask_fit"]],
        res["tauc_raw"][res["mask_fit"]],
        color=COLORS[sheet_name],
        s=14,
        alpha=0.55,
        zorder=3,
        label=f"Daerah Linear ({res['e_lo']:.2f}–{res['e_hi']:.2f} eV, $n={res['n_fit']}$)",
    )

    # Garis ekstrapolasi linear (merah putus-putus ala slide 19)
    slope_sci = res["slope"] / 1e12
    int_sci = abs(res["intercept"]) / 1e12
    ax.plot(
        x_line,
        y_line,
        color="#D62728",
        linestyle="--",
        linewidth=1.8,
        zorder=4,
        label=(
            f"Fit Linear: $y = {slope_sci:.4f}\\times 10^{{12}}x - {int_sci:.4f}\\times 10^{{12}}$\n"
            f"($R^2 = {res['r2']:.4f}$)"
        ),
    )

    # Titik potong pada sumbu X (Y=0)
    ax.scatter([res["eg"]], [0.0], color="#D62728", s=48, zorder=5, clip_on=False)

    # Anotasi panah menunjuk tepat ke perpotongan sumbu X
    ax.annotate(
        f"$E_g = {res['eg']:.3f}$ eV",
        xy=(res["eg"], 0.0),
        xytext=(res["eg"] - 0.34, y_max * 0.24),
        fontsize=11.5,
        fontweight="bold",
        color="#B03A2E",
        bbox=dict(boxstyle="round,pad=0.35", facecolor="#FFF9F0", edgecolor="#D62728", linewidth=1.0),
        arrowprops=dict(arrowstyle="->", color="#111111", lw=1.3, connectionstyle="arc3,rad=0.12"),
        zorder=6,
    )

    setup_origin_axes(ax)
    ax.set_xlim(1.60, 2.82)
    ax.set_ylim(0.0, y_max)

    # Format sumbu Y ilmiah rapi (x 10^11)
    formatter = ScalarFormatter(useMathText=True)
    formatter.set_scientific(True)
    formatter.set_powerlimits((0, 0))
    ax.yaxis.set_major_formatter(formatter)
    ax.yaxis.get_offset_text().set_fontsize(10.5)

    ax.set_xlabel("Energi Foton, $h\\nu$ (eV)", fontsize=12, fontweight="bold", labelpad=8)
    ax.set_ylabel("$(\\alpha h\\nu)^2$ ($\\mathrm{cm}^{-2}\\,\\mathrm{eV}^2$)", fontsize=12, fontweight="bold", labelpad=8)
    ax.set_title(f"Kurva Tauc Plot Film Tipis CdS — {label} (Direct Band Gap)", fontsize=12.8, fontweight="bold", pad=14)
    ax.legend(frameon=True, facecolor="white", edgecolor="#222222", framealpha=0.96, fontsize=9.3, loc="upper left")

    plt.tight_layout()
    fname = f"{idx}_tauc_plot_{sheet_name.replace(' ', '_')}.png"
    plt.savefig(os.path.join(OUT_DIR, fname), dpi=300)
    plt.close(fig)

# ==========================================
# GRAFIK 5: TAUC PLOT GABUNGAN KETIGA SAMPEL (ALA GAMBAR 6 MODUL)
# ==========================================
fig, ax = plt.subplots(figsize=(8.6, 5.8), dpi=300)
y_global_max = 4.0e11

annot_offsets = {
    "sampel 1": (2.02, 1.78e11),
    "sampel 2": (1.88, 1.15e11),
    "sampel 3": (1.76, 0.56e11),
}

for sheet_name in wb_in.sheetnames:
    res = results[sheet_name]
    label = DISPLAY_NAMES[sheet_name]
    col = COLORS[sheet_name]
    ord_i = res["order"]
    E_s = res["E"][ord_i]
    Y_s = res["tauc_plot"][ord_i]
    m_zoom = (E_s >= 1.60) & (E_s <= 2.82)

    ax.plot(
        E_s[m_zoom],
        Y_s[m_zoom],
        color=col,
        linewidth=1.9,
        label=f"{label} ($E_g = {res['eg']:.3f}$ eV, $R^2 = {res['r2']:.4f}$)",
    )

    # Garis regresi ekstrapolasi ke Y=0
    x_end = (y_global_max * 0.94 - res["intercept"]) / res["slope"]
    x_line = np.linspace(res["eg"], x_end, 150)
    y_line = res["slope"] * x_line + res["intercept"]
    ax.plot(x_line, y_line, color=col, linestyle="--", linewidth=1.35, alpha=0.85)
    ax.scatter([res["eg"]], [0.0], color=col, s=42, zorder=5, clip_on=False)

    tx, ty = annot_offsets[sheet_name]
    ax.annotate(
        f"{label}: {res['eg']:.3f} eV",
        xy=(res["eg"], 0.0),
        xytext=(tx, ty),
        fontsize=9.8,
        fontweight="bold",
        color=col,
        bbox=dict(boxstyle="round,pad=0.25", facecolor="white", edgecolor=col, linewidth=0.9, alpha=0.95),
        arrowprops=dict(arrowstyle="->", color=col, lw=1.1, connectionstyle="arc3,rad=0.1"),
        zorder=6,
    )

setup_origin_axes(ax)
ax.set_xlim(1.60, 2.82)
ax.set_ylim(0.0, y_global_max)
formatter = ScalarFormatter(useMathText=True)
formatter.set_scientific(True)
formatter.set_powerlimits((0, 0))
ax.yaxis.set_major_formatter(formatter)
ax.yaxis.get_offset_text().set_fontsize(10.5)

ax.set_xlabel("Energi Foton, $h\\nu$ (eV)", fontsize=12, fontweight="bold", labelpad=8)
ax.set_ylabel("$(\\alpha h\\nu)^2$ ($\\mathrm{cm}^{-2}\\,\\mathrm{eV}^2$)", fontsize=12, fontweight="bold", labelpad=8)
ax.set_title("Perbandingan Kurva Tauc Plot Film Tipis CdS (Sampel 1, 2, dan 3)", fontsize=13, fontweight="bold", pad=14)
ax.legend(frameon=True, facecolor="white", edgecolor="#222222", framealpha=0.96, fontsize=10.0, loc="upper left")

plt.tight_layout()
plt.savefig(os.path.join(OUT_DIR, "5_tauc_plot_gabungan_CdS.png"), dpi=300)
plt.close(fig)

# ==========================================
# BUAT FILE EXCEL HASIL PENGOLAHAN (DENGAN RUMUS DINAMIS)
# ==========================================
wb_out = openpyxl.Workbook()
ws_sum = wb_out.active
ws_sum.title = "Ringkasan"

header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
header_fill = PatternFill(start_color="1B4F72", end_color="1B4F72", fill_type="solid")
sub_fill = PatternFill(start_color="D6EAF8", end_color="D6EAF8", fill_type="solid")
bold_font = Font(name="Calibri", size=11, bold=True)
norm_font = Font(name="Calibri", size=11)
thin = Side(border_style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

# Judul & Parameter Global di Sheet Ringkasan
ws_sum["A1"] = "HASIL PENGOLAHAN DATA CELAH PITA SEMIKONDUKTOR CdS (METODE TAUC PLOT)"
ws_sum["A1"].font = Font(name="Calibri", size=14, bold=True, color="1B4F72")
ws_sum.merge_cells("A1:I1")

params = [
    ("Ketebalan Film (d)", D_NM, "nm"),
    ("Ketebalan Film (d)", D_CM, "cm"),
    ("Konstanta Planck (h)", H_EVS, "eV·s"),
    ("Kecepatan Cahaya (c)", C_MS, "m/s"),
    ("Konstanta Beer-Lambert (ln 10)", BEER_CONST, "-"),
    ("Jenis Transisi CdS", "Direct Band Gap (m = 1/2)", "Plot (αhν)² vs hν"),
]
ws_sum["A3"] = "Parameter Pengolahan"
ws_sum["B3"] = "Nilai"
ws_sum["C3"] = "Satuan / Keterangan"
for col_i in range(1, 4):
    c = ws_sum.cell(3, col_i)
    c.font = header_font
    c.fill = header_fill
    c.alignment = Alignment(horizontal="center")
    c.border = border

for idx, (k, v, u) in enumerate(params, start=4):
    ws_sum.cell(idx, 1, k).font = bold_font
    c_val = ws_sum.cell(idx, 2, v)
    c_val.font = norm_font
    if isinstance(v, float) and (v < 1e-3 or v > 1e5):
        c_val.number_format = "0.000E+00"
    ws_sum.cell(idx, 3, u).font = norm_font
    for col_i in range(1, 4):
        ws_sum.cell(idx, col_i).border = border

# Tabel Rekapitulasi Eg
row_start = 12
headers_sum = [
    "Sampel",
    "λ_maks (nm)",
    "A_maks (a.u.)",
    "Rentang Fit hν (eV)",
    "Rentang Fit λ (nm)",
    "Jumlah Titik (n)",
    "Slope (cm⁻² eV)",
    "Intercept (cm⁻² eV²)",
    "R²",
    "Energi Gap, Eg (eV)",
]
for col_i, h_txt in enumerate(headers_sum, start=1):
    c = ws_sum.cell(row_start, col_i, h_txt)
    c.font = header_font
    c.fill = header_fill
    c.alignment = Alignment(horizontal="center", wrap_text=True)
    c.border = border

for idx, sheet_name in enumerate(wb_in.sheetnames, start=1):
    r_cur = row_start + idx
    res = results[sheet_name]
    sname = DISPLAY_NAMES[sheet_name]

    # Buat sheet per sampel terlebih dahulu agar tahu rentang baris fit
    ws_s = wb_out.create_sheet(title=sname)
    ws_s["A1"] = f"TABEL PENGOLAHAN DATA TAUC PLOT — {sname.upper()} (FILM TIPIS CdS, d = 50 nm)"
    ws_s["A1"].font = Font(name="Calibri", size=13, bold=True, color="1B4F72")
    ws_s.merge_cells("A1:H1")

    cols_s = [
        "No.",
        "λ (nm)",
        "A (a.u.)",
        "α = 2.3026·A/d (cm⁻¹)",
        "E = hc/λ (eV)",
        "(αE)² (cm⁻² eV²)",
        "E_fit (eV)",
        "(αE)²_fit (cm⁻² eV²)",
    ]
    for ci, ct in enumerate(cols_s, start=1):
        c = ws_s.cell(3, ci, ct)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        c.border = border

    n_rows = len(res["wl"])
    fit_rows = []
    for i in range(n_rows):
        rr = 4 + i
        ws_s.cell(rr, 1, i + 1)
        ws_s.cell(rr, 2, float(res["wl"][i])).number_format = "0.00"
        ws_s.cell(rr, 3, float(res["A"][i])).number_format = "0.000"
        # Rumus Excel dinamis mengacu ke parameter di sheet Ringkasan
        ws_s.cell(rr, 4, f"=Ringkasan!$B$8*C{rr}/Ringkasan!$B$5").number_format = "0.00E+00"
        ws_s.cell(rr, 5, f"=(Ringkasan!$B$6*Ringkasan!$B$7)/(B{rr}*1E-9)").number_format = "0.0000"
        ws_s.cell(rr, 6, f"=(D{rr}*E{rr})^2").number_format = "0.00E+00"
        if res["mask_fit"][i]:
            ws_s.cell(rr, 7, f"=E{rr}").number_format = "0.0000"
            ws_s.cell(rr, 8, f"=F{rr}").number_format = "0.00E+00"
            fit_rows.append(rr)

    last_row = 3 + n_rows
    # Kotak hasil regresi linear di samping tabel (Kolom J-K)
    ws_s["J3"] = "Parameter Regresi Tauc"
    ws_s["K3"] = "Nilai"
    for ci in (10, 11):
        c = ws_s.cell(3, ci)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center")
        c.border = border

    reg_items = [
        ("Rentang Fit E_min (eV)", f"=MIN(G4:G{last_row})", "0.0000"),
        ("Rentang Fit E_max (eV)", f"=MAX(G4:G{last_row})", "0.0000"),
        ("Jumlah Titik Fit (n)", f"=COUNT(G4:G{last_row})", "0"),
        ("Slope (m)", f"=SLOPE(H4:H{last_row},G4:G{last_row})", "0.0000E+00"),
        ("Intercept (c)", f"=INTERCEPT(H4:H{last_row},G4:G{last_row})", "0.0000E+00"),
        ("Koefisien Determinasi (R²)", f"=RSQ(H4:H{last_row},G4:G{last_row})", "0.000000"),
        ("Energi Gap, Eg = -c/m (eV)", "=-K8/K7", "0.0000"),
    ]
    for ri, (rk, rf, numf) in enumerate(reg_items, start=4):
        c1 = ws_s.cell(ri, 10, rk)
        c2 = ws_s.cell(ri, 11, rf)
        c1.font = bold_font if "Energi Gap" in rk else norm_font
        c2.font = bold_font if "Energi Gap" in rk else norm_font
        if "Energi Gap" in rk:
            c1.fill = sub_fill
            c2.fill = sub_fill
        c2.number_format = numf
        c1.border = border
        c2.border = border

    # Atur lebar kolom sheet sampel
    col_widths_s = [7, 11, 11, 22, 14, 18, 13, 18, 3, 28, 18]
    for ci, w in enumerate(col_widths_s, start=1):
        ws_s.column_dimensions[get_column_letter(ci)].width = w

    # Isi baris ringkasan dengan referensi formula langsung ke sheet masing-masing
    ws_sum.cell(r_cur, 1, sname).font = bold_font
    ws_sum.cell(r_cur, 2, round(res["wl_amax"], 2)).number_format = "0.00"
    ws_sum.cell(r_cur, 3, round(res["A_max"], 3)).number_format = "0.000"
    ws_sum.cell(r_cur, 4, f"{res['e_lo']:.4f} – {res['e_hi']:.4f}")
    ws_sum.cell(r_cur, 5, f"{res['wl_fit_min']:.1f} – {res['wl_fit_max']:.1f}")
    ws_sum.cell(r_cur, 6, f"='{sname}'!K6").number_format = "0"
    ws_sum.cell(r_cur, 7, f"='{sname}'!K7").number_format = "0.0000E+00"
    ws_sum.cell(r_cur, 8, f"='{sname}'!K8").number_format = "0.0000E+00"
    ws_sum.cell(r_cur, 9, f"='{sname}'!K9").number_format = "0.0000"
    c_eg = ws_sum.cell(r_cur, 10, f"='{sname}'!K10")
    c_eg.font = bold_font
    c_eg.fill = sub_fill
    c_eg.number_format = "0.000"

    for ci in range(1, 11):
        ws_sum.cell(r_cur, ci).border = border
        if ci >= 2:
            ws_sum.cell(r_cur, ci).alignment = Alignment(horizontal="center")

# Rata-rata Eg di sheet Ringkasan
r_avg = row_start + 4
ws_sum.cell(r_avg, 1, "Rata-rata Eg").font = bold_font
ws_sum.merge_cells(start_row=r_avg, start_column=1, end_row=r_avg, end_column=9)
c_avg = ws_sum.cell(r_avg, 10, f"=AVERAGE(J{row_start+1}:J{row_start+3})")
c_avg.font = bold_font
c_avg.number_format = "0.000"
for ci in range(1, 11):
    ws_sum.cell(r_avg, ci).border = border
c_avg.alignment = Alignment(horizontal="center")

# Catatan metodologi
ws_sum["A18"] = "Catatan:"
ws_sum["A18"].font = bold_font
ws_sum["A19"] = "1. Data mentah difilter pada rentang 300–800 nm sesuai Prosedur Percobaan modul (menghindari noise detektor di <200 nm)."
ws_sum["A20"] = "2. Nilai koefisien absorpsi mengikuti Hukum Beer-Lambert (hal. 7 modul): α = 2.3026·A/d dengan d = 50 nm = 5×10⁻⁶ cm. Jika memakai α = A/d (hal. 9 modul), nilai Eg identik 100%."
ws_sum["A21"] = "3. Pada kurva Tauc Plot PNG, nilai A < 0 (fluktuasi baseline substrat di panjang gelombang panjang) di-nol-kan untuk visualisasi; seluruh titik regresi linear berada di wilayah A > 0."

col_widths_sum = [28, 14, 14, 20, 18, 15, 18, 20, 10, 18]
for ci, w in enumerate(col_widths_sum, start=1):
    ws_sum.column_dimensions[get_column_letter(ci)].width = w

out_xlsx = os.path.join(OUT_DIR, "Pengolahan_Data_Energi_Gap_CdS.xlsx")
wb_out.save(out_xlsx)
print("Saved Excel:", out_xlsx)
print("All plots and Excel generated successfully!")
