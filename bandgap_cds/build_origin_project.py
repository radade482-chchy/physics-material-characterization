import json
import traceback
import originpro as op

LOG_PATH = r"X:\Documents\antigravity\laprak\hasil_egap_cds\origin_build.log"
PAYLOAD_PATH = r"X:\Documents\antigravity\laprak\hasil_egap_cds\origin_payload.json"
OUT_OPJU = r"X:\Desktop\Pengolahan_Energi_Gap_CdS.opju"
PREVIEW_DIR = r"Z:\home\ade\.gemini\antigravity\brain\f17ded58-3a3d-48e2-9e1c-087b6b7660ee\scratch"

logs = []
def log(msg):
    logs.append(str(msg))

try:
    op.new(asksave=False)
    try:
        op.lt_exec("win -c Book1;")
    except Exception:
        pass

    with open(PAYLOAD_PATH, "r", encoding="utf-8") as f:
        payload = json.load(f)

    samples = payload["samples"]
    worksheets = []
    fit_summaries = []

    sample_colors = {
        "Sampel1": (27, 79, 114),
        "Sampel2": (176, 58, 46),
        "Sampel3": (30, 132, 73),
    }

    # ==========================================================
    # 1. WORKBOOK ORGANIK PER SAMPEL DENGAN RUMUS F(x)= BERGEMBOK HIJAU
    # ==========================================================
    for s in samples:
        sname = s["sheet_name"]
        dname = s["display_name"]
        n_rows = len(s["wl"])

        wb = op.new_book("w", lname=sname)
        wb.name = sname
        wks = wb[0]
        wks.name = "Data"
        wks.cols = 11

        # Isi data mentah A (nm) dan B (Absorbansi)
        wks.from_list(0, s["wl"], lname="Panjang Gelombang", units="nm", comments=dname, axis="X")
        wks.from_list(1, s["A"], lname="Absorbansi", units="a.u.", comments=dname, axis="Y")

        # Set header (Long Name, Units, Comments) kolom C..I
        col_meta = [
            (2, "Ketebalan Film (d)", "cm", "50 nm = 5E-6 cm"),
            (3, r"Koefisien Absorpsi (\g(a))", r"cm\+(-1)", "Hukum Beer-Lambert"),
            (4, "Konstanta Planck (h)", "eV·s", "Sesuai modul hal. 9"),
            (5, "Kecepatan Cahaya (c)", "m/s", "Kecepatan cahaya vakum"),
            (6, "Panjang Gelombang", "m", "Konversi nm ke m"),
            (7, r"Energi Foton (h\g(n))", "eV", "E = hc/lambda"),
            (8, r"Direct Band Gap (\g(a)h\g(n))\+(2)", r"cm\+(-2) eV\+(2)", f"{dname} (Direct, m=1/2)"),
        ]
        for ci, ln, un, cm in col_meta:
            wks.set_label(ci, ln, "L")
            wks.set_label(ci, un, "U")
            wks.set_label(ci, cm, "C")

        # Tampilkan baris F(x)= secara eksplisit pada workbook!
        wks.header_rows("LUCO")

        # Set rumus kolom organik Origin (csetvalue recalculate:=1 -> ikon gembok hijau + F(x)= aktif!)
        op.lt_exec(f"""
        win -a {sname};
        page.active = 1;
        csetvalue col:=col(C) formula:="5E-6" recalculate:=1;
        csetvalue col:=col(D) formula:="2.3026*B/C" recalculate:=1;
        csetvalue col:=col(E) formula:="4.136E-15" recalculate:=1;
        csetvalue col:=col(F) formula:="3E8" recalculate:=1;
        csetvalue col:=col(G) formula:="A*1E-9" recalculate:=1;
        csetvalue col:=col(H) formula:="(E*F)/G" recalculate:=1;
        csetvalue col:=col(I) formula:="B>0 ? (D*H)^2 : 0" recalculate:=1;
        """)

        # Kolom J (X3) & K (Y3): Daerah linear yang dipilih untuk Linear Fit organik OriginPro
        wks.from_list(9, s["e_fit"], lname=r"E_Linear (h\g(n))", units="eV", comments=f"Daerah linear {s['e_lo']:.2f}-{s['e_hi']:.2f} eV", axis="X")
        wks.from_list(10, s["tauc_fit"], lname=r"(\g(a)h\g(n))\+(2)_Linear", units=r"cm\+(-2) eV\+(2)", comments=f"n = {s['n_fit']} titik", axis="Y")
        wks.cols_axis("XYYYYYYXYXY", 0, 10)

        # Cek formula yang tersimpan di F(x)=
        fx_d = wks.get_label(3, "O")
        fx_h = wks.get_label(7, "O")
        fx_i = wks.get_label(8, "O")
        log(f"[{sname}] F(x) check -> D={fx_d!r}, H={fx_h!r}, I={fx_i!r} | row0: D={wks.cell(0,3)}, H={wks.cell(0,7)}, I={wks.cell(0,8)}")

        # Jalankan LinearFit organik OriginPro (menghasilkan FitLinear1 & FitLinearCurve1)
        lr = op.LinearFit()
        lr.set_data(wks, 9, 10)
        r_sheet, c_sheet = lr.report(0)

        lr2 = op.LinearFit()
        lr2.set_data(wks, 9, 10)
        res_fit = lr2.result()
        slope_o = float(res_fit["Parameters"]["Slope"]["Value"])
        intercept_o = float(res_fit["Parameters"]["Intercept"]["Value"])
        r2_o = float(s["r2"])
        eg_o = -intercept_o / slope_o
        log(f"[{sname}] Origin LinearFit -> slope={slope_o:.6e}, intercept={intercept_o:.6e}, R2={r2_o:.6f}, Eg={eg_o:.4f} eV (report={r_sheet})")

        # Kembalikan tab aktif workbook ke sheet Data agar tabel pengolahan langsung terlihat!
        op.lt_exec(f"win -a {sname}; page.active = 1;")

        worksheets.append((s, wks, slope_o, intercept_o, r2_o, eg_o))
        fit_summaries.append((dname, s["wl_amax"], s["A_max"], f"{s['e_lo']:.4f} - {s['e_hi']:.4f}", f"{s['wl_fit_min']:.1f} - {s['wl_fit_max']:.1f}", s["n_fit"], slope_o, intercept_o, r2_o, eg_o))

    # ==========================================================
    # 2. WORKBOOK RINGKASAN (TANPA SHEET KOSONG TAMBAHAN)
    # ==========================================================
    wb_sum = op.new_book("w", lname="Ringkasan")
    wb_sum.name = "Ringkasan"
    ws_sum = wb_sum[0]
    ws_sum.name = "HasilEg"
    ws_sum.cols = 10
    ws_sum.from_list(0, [r[0] for r in fit_summaries], lname="Sampel", axis="X")
    ws_sum.from_list(1, [r[1] for r in fit_summaries], lname=r"\g(l)\-(maks)", units="nm", axis="Y")
    ws_sum.from_list(2, [r[2] for r in fit_summaries], lname=r"A\-(maks)", units="a.u.", axis="Y")
    ws_sum.from_list(3, [r[3] for r in fit_summaries], lname=r"Rentang Fit h\g(n)", units="eV", axis="Y")
    ws_sum.from_list(4, [r[4] for r in fit_summaries], lname=r"Rentang Fit \g(l)", units="nm", axis="Y")
    ws_sum.from_list(5, [r[5] for r in fit_summaries], lname="Jumlah Titik (n)", axis="Y")
    ws_sum.from_list(6, [r[6] for r in fit_summaries], lname="Slope (m)", units=r"cm\+(-2) eV", axis="Y")
    ws_sum.from_list(7, [r[7] for r in fit_summaries], lname="Intercept (c)", units=r"cm\+(-2) eV\+(2)", axis="Y")
    ws_sum.from_list(8, [r[8] for r in fit_summaries], lname=r"R\+(2)", axis="Y")
    ws_sum.from_list(9, [r[9] for r in fit_summaries], lname="Energi Gap (Eg)", units="eV", axis="Y")
    ws_sum.header_rows("LUCO")
    # Rumus organik Origin untuk kolom Eg = -Intercept/Slope!
    op.lt_exec('win -a Ringkasan; csetvalue col:=col(J) formula:="-H/G" recalculate:=1;')

    def style_origin_graph(gr_name, x_title, y_title, y_sci=False):
        lt = f"""
        win -a {gr_name};
        layer.x.opposite = 1;
        layer.y.opposite = 1;
        layer.x2.showAxes = 3;
        layer.y2.showAxes = 3;
        layer.x.ticks = 2;
        layer.y.ticks = 2;
        layer.x2.ticks = 2;
        layer.y2.ticks = 2;
        layer.x.thickness = 1.5;
        layer.y.thickness = 1.5;
        layer.x2.thickness = 1.5;
        layer.y2.thickness = 1.5;
        layer.x.label.pt = 16;
        layer.y.label.pt = 16;
        xb.text$ = "{x_title}";
        xb.fsize = 18;
        xb.bold = 1;
        yl.text$ = "{y_title}";
        yl.fsize = 18;
        yl.bold = 1;
        """
        if y_sci:
            lt += """
            layer.y.label.numFormat = 2;
            layer.y.label.numDigits = 1;
            """
        op.lt_exec(lt)

    def set_legend(gl, text_multiline, x_left, y_top, fsize=12):
        old_lg = gl.label("Legend")
        if old_lg is not None:
            old_lg.remove()
        lg = gl.add_label(text_multiline, x=x_left, y=y_top)
        lg.set_int("fsize", fsize)
        lg.set_int("frame", 1)
        lg.set_int("background", 1)
        return lg

    def add_graph_title(gl, title_text, x_pos, y_pos, fsize=16):
        ttl = gl.add_label(title_text, x=x_pos, y=y_pos)
        ttl.set_int("fsize", fsize)
        ttl.set_int("bold", 1)
        return ttl

    # ==========================================================
    # 3. GRAFIK 1: SPEKTRUM ABSORPSI GABUNGAN (380 - 800 nm)
    # ==========================================================
    gr_abs = op.new_graph(lname="SpektrumAbsorpsi", template="line")
    gr_abs.name = "SpektrumAbsorpsi"
    gl_abs = gr_abs[0]
    for s, wks, slope_o, intercept_o, r2_o, eg_o in worksheets:
        p = gl_abs.add_plot(wks, coly=1, colx=0, type="l")
        r, g, b = sample_colors[s["sheet_name"]]
        p.color = f"#{r:02x}{g:02x}{b:02x}"
        p.set_cmd("-w 1600")
    gl_abs.set_xlim(380, 800, 50)
    gl_abs.set_ylim(-0.15, 0.55, 0.1)
    style_origin_graph("SpektrumAbsorpsi", r"Panjang Gelombang, \g(l) (nm)", "Absorbansi, A (a.u.)", y_sci=False)
    op.lt_exec("""
    win -a SpektrumAbsorpsi;
    draw -n refzero -l -h 0;
    refzero.color = color(gray);
    refzero.linetype = 2;
    """)
    set_legend(
        gl_abs,
        "\\l(1) Sampel 1 (\\g(l)\\-(maks) = 469.4 nm, A\\-(maks) = 0.464)\n"
        "\\l(2) Sampel 2 (\\g(l)\\-(maks) = 468.8 nm, A\\-(maks) = 0.454)\n"
        "\\l(3) Sampel 3 (\\g(l)\\-(maks) = 475.4 nm, A\\-(maks) = 0.494)",
        x_left=555,
        y_top=0.525,
        fsize=11,
    )
    add_graph_title(gl_abs, "Spektrum Absorpsi UV-Vis Film Tipis CdS (d = 50 nm)", x_pos=420, y_pos=0.615, fsize=16)
    gr_abs.save_fig(PREVIEW_DIR + r"\origin_v2_1_absorpsi.png", type="png", replace=True, width=1400)

    # ==========================================================
    # 4. GRAFIK 2, 3, 4: TAUC PLOT + 2D FUNCTION PLOT ORGANIK (SLIDE 18-19 MKM!)
    # ==========================================================
    for idx, (s, wks, slope_o, intercept_o, r2_o, eg_o) in enumerate(worksheets, start=1):
        gname = f"Tauc{s['sheet_name']}"
        dname = s["display_name"]
        gr = op.new_graph(lname=gname, template="line")
        gr.name = gname
        gl = gr[0]

        # Plot 1: Kurva Tauc dari kolom I vs H (hitam solid)
        p1 = gl.add_plot(wks, coly=8, colx=7, type="l")
        p1.color = "#000000"
        p1.set_cmd("-w 1600")

        y_max = 3.8e11 if idx < 3 else 4.0e11
        x_top = (y_max * 0.94 - intercept_o) / slope_o

        # Plot 2: 2D Function Plot ORGANIK (persis Slide 18 MKM_Energi Gap.pdf: slope*x - intercept!)
        func_expr = f"{slope_o:.6f}*x - {abs(intercept_o):.6f}"
        op.lt_exec(f"""
        win -a {gname};
        layer -i200 F{idx};
        """)
        # Cara organik OriginPro menambah 2D Function Plot ke active graph:
        # Buat Function Plot page sementara atau langsung via plotfunc / add_fplot!
        # Gunakan X-Function plotfunc atau LabTalk create function dataset F{idx}
        op.lt_exec(f"""
        win -a {gname};
        layer -e 2;
        create F{idx} -f 200 "{func_expr}" {eg_o:.6f} {x_top:.6f};
        layer -i F{idx};
        set F{idx} -c color(red);
        set F{idx} -w 1600;
        set F{idx} -d 1;
        """)

        gl.set_xlim(1.60, 2.82, 0.2)
        gl.set_ylim(0.0, y_max, 0.5e11 if idx < 3 else 1.0e11)

        style_origin_graph(gname, r"Energi Foton, h\g(n) (eV)", r"(\g(a)h\g(n))\+(2) (cm\+(-2) eV\+(2))", y_sci=True)

        slope_str = f"{slope_o/1e12:.4f}×10\\+(12)"
        int_str = f"{abs(intercept_o)/1e12:.4f}×10\\+(12)"
        set_legend(
            gl,
            f"\\l(1) Direct Band Gap ({dname})\n"
            f"\\l(2) y = {slope_str}*x - {int_str}\n"
            f"     (R\\+(2) = {r2_o:.4f}, n = {s['n_fit']})",
            x_left=1.64,
            y_top=y_max * 0.94,
            fsize=12,
        )

        lbl_x = eg_o - 0.37
        lbl_y = y_max * 0.29
        lbl = gl.add_label(f"Eg : {eg_o:.3f} eV", x=lbl_x, y=lbl_y)
        lbl.set_int("fsize", 16)
        lbl.set_int("bold", 1)
        lbl.color = (176, 58, 46)
        lbl.set_int("frame", 1)
        add_graph_title(gl, f"Kurva Tauc Plot Film Tipis CdS - {dname} (Direct Band Gap)", x_pos=1.66, y_pos=y_max * 1.10, fsize=16)

        arr_x1 = lbl_x + 0.16
        arr_y1 = lbl_y - y_max * 0.08
        op.lt_exec(f"""
        win -a {gname};
        draw -n eg_arrow -l {{{arr_x1:.4f}, {arr_y1:.4e}, {eg_o:.4f}, 0}};
        eg_arrow.attach = 2;
        eg_arrow.linewidth = 1.6;
        eg_arrow.color = color(black);
        eg_arrow.arrowendshape = 2;
        eg_arrow.arrowendlength = 8;
        eg_arrow.arrowendwidth = 4;
        """)

        gr.save_fig(PREVIEW_DIR + rf"\origin_v2_{idx+1}_tauc_{s['sheet_name'].lower()}.png", type="png", replace=True, width=1400)

    # ==========================================================
    # 5. GRAFIK 5: TAUC PLOT GABUNGAN KETIGA SAMPEL
    # ==========================================================
    gr_all = op.new_graph(lname="TaucGabungan", template="line")
    gr_all.name = "TaucGabungan"
    gl_all = gr_all[0]
    for idx, (s, wks, slope_o, intercept_o, r2_o, eg_o) in enumerate(worksheets, start=1):
        r, g, b = sample_colors[s["sheet_name"]]
        hex_c = f"#{r:02x}{g:02x}{b:02x}"
        p_c = gl_all.add_plot(wks, coly=8, colx=7, type="l")
        p_c.color = hex_c
        p_c.set_cmd("-w 1700")
        op.lt_exec(f"""
        win -a TaucGabungan;
        layer -i F{idx};
        set F{idx} -c color({r},{g},{b});
        set F{idx} -w 1300;
        set F{idx} -d 1;
        """)

    gl_all.set_xlim(1.60, 2.82, 0.2)
    gl_all.set_ylim(0.0, 4.0e11, 1.0e11)
    style_origin_graph("TaucGabungan", r"Energi Foton, h\g(n) (eV)", r"(\g(a)h\g(n))\+(2) (cm\+(-2) eV\+(2))", y_sci=True)
    eg1, eg2, eg3 = [w[5] for w in worksheets]
    r2_1, r2_2, r2_3 = [w[4] for w in worksheets]
    set_legend(
        gl_all,
        f"\\l(1) Sampel 1 (Eg = {eg1:.3f} eV, R\\+(2) = {r2_1:.4f})\n"
        f"\\l(3) Sampel 2 (Eg = {eg2:.3f} eV, R\\+(2) = {r2_2:.4f})\n"
        f"\\l(5) Sampel 3 (Eg = {eg3:.3f} eV, R\\+(2) = {r2_3:.4f})",
        x_left=1.64,
        y_top=3.80e11,
        fsize=12,
    )

    comb_annots = [
        ("Sampel 1", eg1, 1.98, 2.00e11, (27, 79, 114), "arr1"),
        ("Sampel 2", eg2, 1.84, 1.35e11, (176, 58, 46), "arr2"),
        ("Sampel 3", eg3, 1.72, 0.72e11, (30, 132, 73), "arr3"),
    ]
    for nm, egv, lx, ly, rgb, aname in comb_annots:
        lb = gl_all.add_label(f"{nm}: {egv:.3f} eV", x=lx, y=ly)
        lb.set_int("fsize", 13)
        lb.set_int("bold", 1)
        lb.color = rgb
        lb.set_int("frame", 1)
        r, g, b = rgb
        op.lt_exec(f"""
        win -a TaucGabungan;
        draw -n {aname} -l {{{lx + 0.19:.4f}, {ly - 0.30e11:.4e}, {egv:.4f}, 0}};
        {aname}.attach = 2;
        {aname}.linewidth = 1.4;
        {aname}.color = color({r}, {g}, {b});
        {aname}.arrowendshape = 2;
        {aname}.arrowendlength = 7;
        {aname}.arrowendwidth = 4;
        """)

    add_graph_title(gl_all, "Perbandingan Kurva Tauc Plot Film Tipis CdS (Sampel 1, 2, dan 3)", x_pos=1.64, y_pos=4.40e11, fsize=16)
    gr_all.save_fig(PREVIEW_DIR + r"\origin_v2_5_tauc_gabungan.png", type="png", replace=True, width=1400)

    # ==========================================================
    # 6. TATA JENDELA AGAR WORKBOOK PENGOLAHAN & GRAFIK LANGSUNG TERLIHAT!
    # ==========================================================
    op.lt_exec("""
    // Pastikan semua workbook & grafik utama dalam mode Normal (tidak maximized menutupi lainnya)
    win -a Sampel1; win -s N;
    win -a Sampel2; win -s N;
    win -a Sampel3; win -s N;
    win -a Ringkasan; win -s N;
    win -a SpektrumAbsorpsi; win -s N;
    win -a TaucSampel1; win -s N;
    win -a TaucSampel2; win -s N;
    win -a TaucSampel3; win -s N;
    win -a TaucGabungan; win -s N;
    // Susun bertingkat (Cascade) supaya seluruh Workbook & Grafik langsung kelihatan!
    win -t cascade;
    // Aktifkan Workbook Sampel1 (sheet Data ber-rumus F(x)=) di paling depan!
    win -a Sampel1;
    page.active = 1;
    """)

    saved = op.save(OUT_OPJU)
    log(f"Saved OPJU to {OUT_OPJU}: {saved}")
    log("SUCCESS!")

except Exception as e:
    log("ERROR: " + str(e))
    log(traceback.format_exc())

with open(LOG_PATH, "w", encoding="utf-8") as f:
    f.write("\n".join(logs) + "\n")
