import os
import re
import zipfile
import xml.etree.ElementTree as ET
import openpyxl

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def get_sheet_xml_map(xlsx_path):
    """Return dict mapping sheet name -> raw XML string inside the zip."""
    out = {}
    with zipfile.ZipFile(xlsx_path, "r") as z:
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        ns_wb = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        r_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        rid_to_target = {}
        for rel in rels_xml:
            rid_to_target[rel.attrib["Id"]] = rel.attrib["Target"].lstrip("/")
        for sh in wb_xml.findall(".//s:sheet", ns_wb):
            name = sh.attrib["name"]
            rid = sh.attrib[r_ns]
            target = rid_to_target.get(rid, "")
            if not target.startswith("xl/"):
                target = "xl/" + target
            if target in z.namelist():
                out[name] = (target, z.read(target).decode("utf-8", "replace"))
    return out


def get_sheet_related_xmls(xlsx_path, sheet_target):
    """Return list of (target_path, xml_str) linked from a sheet's .rels (tables, drawings, charts)."""
    results = []
    sheet_dir = os.path.dirname(sheet_target).replace("\\", "/")
    sheet_base = os.path.basename(sheet_target)
    rels_path = f"{sheet_dir}/_rels/{sheet_base}.rels"
    with zipfile.ZipFile(xlsx_path, "r") as z:
        if rels_path not in z.namelist():
            return results
        rels_xml = ET.fromstring(z.read(rels_path))
        for rel in rels_xml:
            tgt = rel.attrib.get("Target", "")
            if tgt.startswith("/"):
                norm = tgt.lstrip("/")
            else:
                norm = os.path.normpath(os.path.join(sheet_dir, tgt)).replace("\\", "/")
            if norm in z.namelist():
                results.append((norm, z.read(norm).decode("utf-8", "replace")))
                # If drawing, also pull charts & chart style/color files linked from drawing
                if "drawings/drawing" in norm:
                    d_dir = os.path.dirname(norm).replace("\\", "/")
                    d_base = os.path.basename(norm)
                    d_rels = f"{d_dir}/_rels/{d_base}.rels"
                    if d_rels in z.namelist():
                        dr_xml = ET.fromstring(z.read(d_rels))
                        for drel in dr_xml:
                            ctgt = drel.attrib.get("Target", "")
                            cnorm = ctgt.lstrip("/") if ctgt.startswith("/") else os.path.normpath(os.path.join(d_dir, ctgt)).replace("\\", "/")
                            if cnorm in z.namelist():
                                c_txt = z.read(cnorm).decode("utf-8", "replace")
                                # Also attach any chart style/colors rels
                                c_dir = os.path.dirname(cnorm).replace("\\", "/")
                                c_base = os.path.basename(cnorm)
                                c_rels = f"{c_dir}/_rels/{c_base}.rels"
                                extra = ""
                                if c_rels in z.namelist():
                                    for crel in ET.fromstring(z.read(c_rels)):
                                        stgt = crel.attrib.get("Target", "")
                                        snorm = stgt.lstrip("/") if stgt.startswith("/") else os.path.normpath(os.path.join(c_dir, stgt)).replace("\\", "/")
                                        if snorm in z.namelist():
                                            extra += f"\n<!-- {snorm} -->\n" + z.read(snorm).decode("utf-8", "replace")
                                results.append((cnorm, c_txt + extra))
    return results


def grade_all():
    results = []  # (project_label, task_id, passed, desc, note)

    def record(proj, tid, ok, desc, note=""):
        results.append((proj, tid, bool(ok), desc, note))

    # ==========================================================================
    # PROJECT 1: TAILSPIN TOYS
    # ==========================================================================
    p1 = os.path.join(BASE_DIR, "Project_1_TailspinToys.xlsx")
    wb1 = openpyxl.load_workbook(p1, data_only=False)
    smap1 = get_sheet_xml_map(p1)

    # 1-1: Customers table Banded Rows (showRowStripes=True)
    ws_c = wb1["Customers"]
    t1_ok = False
    if ws_c.tables:
        tbl = list(ws_c.tables.values())[0]
        if tbl.tableStyleInfo and tbl.tableStyleInfo.showRowStripes:
            t1_ok = True
    record("Project 1", "1-1", t1_ok, "Customers: Banded Rows aktif pada tabel")

    # 1-2: Multi-level sort (CountryOrRegion Z-A [US then Canada], StateOrProvince A-Z, PostalCode Asc)
    rows_c = []
    for r in range(2, ws_c.max_row + 1):
        cid = ws_c.cell(r, 1).value
        if cid is not None:
            country = str(ws_c.cell(r, 9).value or "")
            state = str(ws_c.cell(r, 7).value or "")
            postal = str(ws_c.cell(r, 8).value or "")
            rows_c.append((country, state, postal))
    expected_sorted = sorted(rows_c, key=lambda x: (0 if x[0] == "United States" else 1, x[1].upper(), x[2].upper()))
    t2_ok = len(rows_c) >= 20 and (rows_c == expected_sorted)
    record("Project 1", "1-2", t2_ok, "Customers: Sort 3 level (United States -> Canada, StateOrProvince A-Z, PostalCode Asc)")

    # 1-3: Formula in N2 for AVERAGE CurrentAge
    f_n2 = str(ws_c["N2"].value or "").upper().replace(" ", "")
    t3_ok = f_n2.startswith("=") and "AVERAGE(" in f_n2 and ("CURRENTAGE" in f_n2 or "K2" in f_n2 or "K:K" in f_n2)
    record("Project 1", "1-3", t3_ok, "Customers!N2: Rumus =AVERAGE(...) pada kolom CurrentAge")

    # 1-4: Products Weight column formatted to 3 decimal places
    ws_p = wb1["Products"]
    fmts = [str(ws_p.cell(r, 5).number_format or "") for r in range(2, 16)]
    t4_ok = all(".000" in f for f in fmts)
    record("Project 1", "1-4", t4_ok, "Products: Kolom Weight diformat 3 angka di belakang koma (0.000)")

    # 1-5: Orders OrderTotal Above Average conditional formatting (Green Fill with Dark Green Text)
    orders_xml = smap1["Orders"][1]
    t5_ok = ('type="aboveAverage"' in orders_xml) and ('belowAverage="0"' not in orders_xml or 'belowAverage="1"' not in orders_xml)
    if 'belowAverage="1"' in orders_xml:
        t5_ok = False
    record("Project 1", "1-5", t5_ok, "Orders: Conditional Formatting Above Average pada OrderTotal")

    # 1-6: Orders!J2 MAX(OrderTotal)
    ws_o = wb1["Orders"]
    f_j2 = str(ws_o["J2"].value or "").upper().replace(" ", "")
    t6_ok = f_j2.startswith("=") and "MAX(" in f_j2 and ("ORDERTOTAL" in f_j2 or "G2" in f_j2 or "G:G" in f_j2)
    record("Project 1", "1-6", t6_ok, "Orders!J2: Rumus =MAX(...) nilai tertinggi OrderTotal")

    # 1-7: Customers by Order remove duplicate CustomerID only (22 unique CustomerIDs)
    ws_cbo = wb1["Customers by Order"]
    cids = [str(ws_cbo.cell(r, 2).value) for r in range(2, ws_cbo.max_row + 1) if ws_cbo.cell(r, 2).value not in (None, "")]
    t7_ok = (len(cids) == 22) and (len(set(cids)) == 22)
    note_7 = "" if t7_ok else f"(Jumlah baris saat ini: {len(cids)}, seharusnya 22 CustomerID unik)"
    record("Project 1", "1-7", t7_ok, "Customers by Order: Remove Duplicates hanya pada kolom CustomerID", note_7)
    wb1.close()

    # ==========================================================================
    # PROJECT 2: BIKE TOURS
    # ==========================================================================
    p2 = os.path.join(BASE_DIR, "Project_2_BikeTours.xlsx")
    wb2 = openpyxl.load_workbook(p2, data_only=False)
    smap2 = get_sheet_xml_map(p2)
    ws_sb = wb2["Summer Bookings"]
    ws_spb = wb2["Spring Bookings"]

    wrong_sheet_warn = ""
    if ws_spb["M9"].value is not None or ws_spb["M10"].value is not None:
        wrong_sheet_warn = " [PERINGATAN: Ada rumus nyasar di Spring Bookings!M9/M10, seharusnya di Summer Bookings!]"

    # 2-1: Summer Bookings!M9 COUNTIF >= 12
    f_m9 = str(ws_sb["M9"].value or "").upper().replace(" ", "")
    t21_ok = f_m9.startswith("=") and "COUNTIF" in f_m9 and (">=12" in f_m9 or ">11" in f_m9)
    record("Project 2", "2-1", t21_ok, "Summer Bookings!M9: Rumus =COUNTIF(..., \">=12\")", wrong_sheet_warn)

    # 2-2: Summer Bookings!M10 SUMIF >= 12
    f_m10 = str(ws_sb["M10"].value or "").upper().replace(" ", "")
    t22_ok = f_m10.startswith("=") and "SUMIF" in f_m10 and (">=12" in f_m10 or ">11" in f_m10)
    note_22 = wrong_sheet_warn
    if f_m10.startswith("=SUM("):
        note_22 += " [Hati-hati: gunakan SUMIF, bukan SUM biasa!]"
    record("Project 2", "2-2", t22_ok, "Summer Bookings!M10: Rumus =SUMIF(..., \">=12\", ...)", note_22)

    # 2-3: Summer Bookings!C8 Lastname, Firstname with comma and space
    raw_c8 = str(ws_sb["C8"].value or "")
    up_c8 = raw_c8.upper()
    has_comma_space = ('", "' in raw_c8) or ('","," "' in raw_c8.replace(" ", "") or '", ",' in raw_c8)
    # Check order: E8 or Lastname appears before D8 or Firstname, and NOT #HEADERS
    pos_last = up_c8.find("LASTNAME") if "LASTNAME" in up_c8 else up_c8.find("E8")
    pos_first = up_c8.find("FIRSTNAME") if "FIRSTNAME" in up_c8 else up_c8.find("D8")
    t23_ok = up_c8.startswith("=") and ("#HEADERS" not in up_c8) and has_comma_space and (0 <= pos_last < pos_first)
    note_23 = ""
    if "#HEADERS" in up_c8:
        note_23 = "(Salah klik judul header tabel! Klik sel data baris ke-8)"
    elif up_c8.startswith("=") and not has_comma_space:
        note_23 = "(Jangan lupa tanda koma DIIKUTI SPASI: \", \")"
    record("Project 2", "2-3", t23_ok, "Summer Bookings!C8: Gabung Lastname & Firstname dipisah \", \"", note_23)

    # 2-4: Spring Bookings Convert to Range
    t24_ok = (len(ws_spb.tables) == 0) and (ws_spb["A8"].value == "Casual Biker Inn Tour")
    record("Project 2", "2-4", t24_ok, "Spring Bookings: Convert Table to Range (tetap mempertahankan format)")

    # 2-5: Spring Bookings Center Footer Page 1 of ?
    spb_xml = smap2["Spring Bookings"][1]
    m_foot = re.search(r"<oddFooter>(.*?)</oddFooter>", spb_xml, re.S)
    foot_txt = m_foot.group(1) if m_foot else ""
    t25_ok = ("&amp;C" in foot_txt or "&C" in foot_txt) and ("&amp;P" in foot_txt or "&P" in foot_txt) and ("&amp;N" in foot_txt or "&N" in foot_txt)
    record("Project 2", "2-5", t25_ok, "Spring Bookings: Nomor halaman Footer tengah 'Page 1 of ?'")
    wb2.close()

    # ==========================================================================
    # PROJECT 3: FARMERS MARKET
    # ==========================================================================
    p3 = os.path.join(BASE_DIR, "Project_3_FarmersMarket.xlsx")
    smap3 = get_sheet_xml_map(p3)
    sum_rels = get_sheet_related_xmls(p3, smap3["Summer Sales"][0])
    spr_rels = get_sheet_related_xmls(p3, smap3["Spring Sales"][0])

    sum_charts = [(p, x) for p, x in sum_rels if "charts/chart" in p]
    spr_charts = [(p, x) for p, x in spr_rels if "charts/chart" in p]
    sum_draw = next((x for p, x in sum_rels if "drawings/drawing" in p), "")

    # 3-1: Summer Sales 3-D Pie chart using Products & Total, positioned to right of column charts
    has_sum_pie3d = any("pie3DChart" in x and ("$F$9:$F$14" in x or "F9:F14" in x or "$F$8" in x) for _, x in sum_charts)
    # Check drawing anchors: max col >= 11 (right of column charts at B and H)
    cols_anch = [int(c) for c in re.findall(r"<(?:xdr:)?from>.*?<(?:xdr:)?col>(\d+)</(?:xdr:)?col>", sum_draw, re.S)]
    t31_ok = has_sum_pie3d and (len(sum_charts) >= 3) and (max(cols_anch + [0]) >= 11)
    record("Project 3", "3-1", t31_ok, "Summer Sales: Buat 3-D Pie Chart (Products & Total) di sebelah kanan column charts")

    # 3-2: Summer Sales "Top Sellers" chart includes Total for the 3 product groups (F12:F14) and remains barChart
    top_chart_xml = next((x for _, x in sum_charts if "Top Sellers" in x), "")
    ser_count_top = len(re.findall(r"<(?:c:)?ser>", top_chart_xml))
    t32_ok = ("barChart" in top_chart_xml) and (ser_count_top == 4) and ("$F$12:$F$14" in top_chart_xml or "F12:F14" in top_chart_xml)
    note_32 = ""
    if "$F$9:$F$14" in top_chart_xml:
        note_32 = "(Hati-hati: Top Sellers hanya berisi 3 grup produk F12:F14, bukan semua 6 baris F9:F14!)"
    record("Project 3", "3-2", t32_ok, "Summer Sales: Tambah nilai Total 3 produk ke chart 'Top Sellers'", note_32)

    # 3-3: Spring Sales column chart title "New Products", vertical "Gross Sales", horizontal "Months"
    spr_col_xml = next((x for _, x in spr_charts if "barChart" in x), "")
    t33_ok = ("New Products" in spr_col_xml) and ("Gross Sales" in spr_col_xml) and ("Months" in spr_col_xml)
    record("Project 3", "3-3", t33_ok, "Spring Sales: Judul 'New Products' + Axis 'Gross Sales' & 'Months'")

    # 3-4: Spring Sales 3-D Pie chart Style 3 & Monochromatic Palette 2
    spr_pie_xml = next((x for _, x in spr_charts if "pie3DChart" in x), "")
    has_style3 = ('val="3"' in spr_pie_xml) or ('id="287"' in spr_pie_xml) or ("chartStyle" in spr_pie_xml)
    has_mono2 = ("colorStyle" in spr_pie_xml) and ('id="15"' in spr_pie_xml or "variation" in spr_pie_xml)
    t34_ok = has_style3 and has_mono2
    record("Project 3", "3-4", t34_ok, "Spring Sales: 3-D Pie Chart Style 3 & Monochromatic Palette 2")

    # 3-5: Summer Sales switch rows with columns on first column chart (becomes 6 series instead of 3)
    other_bar_xmls = [x for _, x in sum_charts if "barChart" in x and "Top Sellers" not in x]
    t35_ok = any(len(re.findall(r"<(?:c:)?ser>", x)) == 6 for x in other_bar_xmls)
    record("Project 3", "3-5", t35_ok, "Summer Sales: Switch Row/Column pada column chart pertama")

    # ==========================================================================
    # PROJECT 4: TREE INVENTORY
    # ==========================================================================
    p4 = os.path.join(BASE_DIR, "Project_4_TreeInventory.xlsx")
    wb4 = openpyxl.load_workbook(p4, data_only=False)
    ws4 = wb4["Tree Inventory"]
    pm = ws4.page_margins

    # 4-1: Custom Margins 1.0 top/bottom, 0.75 left/right, 0.5 header/footer
    t41_ok = (
        pm is not None
        and abs((pm.top or 0) - 1.0) < 0.03
        and abs((pm.bottom or 0) - 1.0) < 0.03
        and abs((pm.left or 0) - 0.75) < 0.03
        and abs((pm.right or 0) - 0.75) < 0.03
        and abs((pm.header or 0) - 0.5) < 0.03
        and abs((pm.footer or 0) - 0.5) < 0.03
    )
    record("Project 4", "4-1", t41_ok, "Tree Inventory: Custom Margins (Top/Bottom 1.0\", Left/Right 0.75\", Header/Footer 0.5\")")

    # 4-2: Hide row 8
    t42_ok = bool(ws4.row_dimensions[8].hidden)
    record("Project 4", "4-2", t42_ok, "Tree Inventory: Sembunyikan (Hide) baris 8")

    # 4-3: Freeze Panes so row 9 and banner remain visible (A10)
    t43_ok = (str(ws4.freeze_panes or "") == "A10")
    note_43 = "" if t43_ok or not ws4.freeze_panes else f"(Saat ini Freeze Panes di {ws4.freeze_panes}, seharusnya klik baris 10 -> A10)"
    record("Project 4", "4-3", t43_ok, "Tree Inventory: Freeze Panes di baris 10 agar baris 1-9 tetap terlihat", note_43)

    # 4-4: Fix Accessibility Warning (Unmerge A8:F8)
    t44_ok = (len(ws4.merged_cells.ranges) == 0)
    record("Project 4", "4-4", t44_ok, "Tree Inventory: Perbaiki Accessibility Warning (Unmerge A8:F8)")
    wb4.close()

    # ==========================================================================
    # PROJECT 5: CITY SPORTS
    # ==========================================================================
    p5 = os.path.join(BASE_DIR, "Project_5_CitySports.xlsx")
    wb5 = openpyxl.load_workbook(p5, data_only=False)
    smap5 = get_sheet_xml_map(p5)
    ad_xml = smap5["Adult Program"][1]
    ad_rels = get_sheet_related_xmls(p5, smap5["Adult Program"][0])

    # 5-1: Column sparkline in H11 for B11:F11
    t51_ok = (
        "sparklineGroup" in ad_xml
        and 'type="column"' in ad_xml
        and ">H11<" in ad_xml.replace("$", "")
        and "B11:F11" in ad_xml.replace("$", "")
    )
    record("Project 5", "5-1", t51_ok, "Adult Program!H11: Column Sparkline untuk Basketball Years 1-5 (B11:F11)")

    # 5-2: Youth Program table A9:G19
    ws_yp = wb5["Youth Program"]
    t52_ok = any(t.ref.upper() == "A9:G19" for t in ws_yp.tables.values())
    record("Project 5", "5-2", t52_ok, "Youth Program: Buat Table dari range A9:G19 dengan header baris 9")

    # 5-3: Unhide Summary worksheet
    t53_ok = ("Summary" in wb5.sheetnames) and (wb5["Summary"].sheet_state == "visible")
    record("Project 5", "5-3", t53_ok, "City Sports: Unhide worksheet 'Summary'")

    # 5-4: Alternative Text Title "Adult Enrollment" on Adult Program table
    ad_tbl_xmls = [x for p, x in ad_rels if "tables/table" in p]
    t54_ok = any("Adult Enrollment" in x for x in ad_tbl_xmls)
    record("Project 5", "5-4", t54_ok, "Adult Program: Tambahkan Alternative Text Title 'Adult Enrollment' ke tabel")
    wb5.close()

    # ==========================================================================
    # PROJECT 6: DONOR LIST
    # ==========================================================================
    p6 = os.path.join(BASE_DIR, "Project_6_DonorList.xlsx")
    wb6 = openpyxl.load_workbook(p6, data_only=False)
    smap6 = get_sheet_xml_map(p6)
    ws_5k = wb6["$5,000 Donors"]
    ws_25k = wb6["$2,500 Donors"]

    # 6-1: Import Contributors.txt starting at A5 on $5,000 Donors
    t61_ok = (
        str(ws_5k["A5"].value or "").strip() == "Donor"
        and str(ws_5k["B6"].value or "").strip() == "Allen"
        and str(ws_5k["B25"].value or "").strip() == "Zare"
    )
    record("Project 6", "6-1", t61_ok, "$5,000 Donors: Import Contributors.txt mulai di sel A5")

    # 6-2: Clear contents of Named Range "Oregon" (A27:H28 on $2,500 Donors) without deleting rows
    oregon_empty = all(ws_25k.cell(r, c).value is None for r in (27, 28) for c in range(1, 9))
    neighbors_intact = (ws_25k["B26"].value == "Rogers") and (ws_25k["B29"].value == "Voss")
    t62_ok = oregon_empty and neighbors_intact
    record("Project 6", "6-2", t62_ok, "$2,500 Donors: Hapus isi (Clear Contents) pada Named Range 'Oregon'")

    # 6-3: Add worksheet "$1,000 Donors"
    t63_ok = ("$1,000 Donors" in wb6.sheetnames)
    record("Project 6", "6-3", t63_ok, "Donor List: Tambah worksheet baru bernama '$1,000 Donors'")

    # 6-4: Hyperlink C3 on $5,000 Donors to john@bellowscollege.com
    hl_target = ""
    if ws_5k["C3"].hyperlink and ws_5k["C3"].hyperlink.target:
        hl_target = ws_5k["C3"].hyperlink.target.lower()
    else:
        for _, rx in get_sheet_related_xmls(p6, smap6["$5,000 Donors"][0]):
            if "john@bellowscollege.com" in rx.lower():
                hl_target = "mailto:john@bellowscollege.com"
    t64_ok = ("john@bellowscollege.com" in hl_target)
    record("Project 6", "6-4", t64_ok, "$5,000 Donors!C3: Hyperlink email ke john@bellowscollege.com")

    # 6-5: Arrange worksheets so "$5,000 Donors" is first
    t65_ok = (wb6.sheetnames[0] == "$5,000 Donors")
    record("Project 6", "6-5", t65_ok, "Donor List: Geser worksheet '$5,000 Donors' menjadi urutan pertama")
    wb6.close()

    # ==========================================================================
    # PROJECT 7: CAR INVENTORY
    # ==========================================================================
    p7 = os.path.join(BASE_DIR, "Project_7_CarInventory.xlsx")
    wb7 = openpyxl.load_workbook(p7, data_only=False)
    ws7 = wb7["Car Inventory"]

    # 7-1: Print Titles row 9 ($9:$9)
    pt = str(ws7.print_title_rows or "")
    t71_ok = ("9:9" in pt.replace("$", ""))
    record("Project 7", "7-1", t71_ok, "Car Inventory: Print Titles baris 9 ($9:$9) muncul di setiap halaman cetak")

    # 7-2: Replace all "Pickup" with "Truck"
    bodies = [str(ws7.cell(r, 3).value or "") for r in range(10, 41)]
    t72_ok = ("Pickup" not in bodies) and (bodies.count("Truck") == 9)
    record("Project 7", "7-2", t72_ok, "Car Inventory: Replace All teks 'Pickup' menjadi 'Truck' (9 baris)")

    # 7-3: Formula in J10:J40 = 95% of Price
    formulas_j = [str(ws7.cell(r, 10).value or "").upper().replace(" ", "") for r in range(10, 41)]
    all_valid_j = all(
        f.startswith("=") and (f"G{r}" in f or "PRICE" in f) and ("95%" in f or ".95" in f or ",95" in f or "95/100" in f)
        for r, f in zip(range(10, 41), formulas_j)
    )
    note_73 = ""
    if any("*95" in f and "95%" not in f and "95/" not in f and ".95" not in f for f in formulas_j):
        note_73 = "(HATI-HATI: Anda mengetik *95 tanpa tanda % atau 0.95!)"
    record("Project 7", "7-3", all_valid_j, "Car Inventory!J10:J40: Rumus 95% dari Price (=G10*95% atau =G10*0.95)", note_73)

    # 7-4: Wrap Text on cell J9
    t74_ok = bool(ws7["J9"].alignment and ws7["J9"].alignment.wrap_text)
    record("Project 7", "7-4", t74_ok, "Car Inventory!J9: Aktifkan Wrap Text agar tampil 2 baris")

    # 7-5: Apply Rose, Table Style Light 17 to "Inventory" table
    inv_tbl = ws7.tables.get("Inventory")
    t75_ok = bool(inv_tbl and inv_tbl.tableStyleInfo and inv_tbl.tableStyleInfo.name == "TableStyleLight17")
    record("Project 7", "7-5", t75_ok, "Car Inventory: Terapkan 'Rose, Table Style Light 17' pada tabel Inventory")
    wb7.close()

    # ==========================================================================
    # PRINT SCORE REPORT
    # ==========================================================================
    passed_cnt = sum(1 for r in results if r[2])
    total_cnt = len(results)
    score = round(passed_cnt * 1000 / total_cnt)

    print("=" * 78)
    print("        LAPORAN SKOR SIMULASI CERTIPORT MOS EXCEL (MO-200)")
    print("=" * 78)
    cur_proj = None
    for proj, tid, ok, desc, note in results:
        if proj != cur_proj:
            cur_proj = proj
            print(f"\n--- {proj} ---")
        status = "[BENAR]" if ok else "[BELUM]"
        extra = f" {note}" if note else ""
        print(f"  {status} Task {tid}: {desc}{extra}")

    print("\n" + "=" * 78)
    print(f"  TOTAL TASK BENAR : {passed_cnt} / {total_cnt} Task")
    print(f"  SKOR CERTIPORT   : {score} / 1000  (Batas Lulus Resmi: 700)")
    print(f"  STATUS           : {'LULUS (PASS)!' if score >= 700 else 'BELUM LULUS - Yuk perbaiki task yang masih [BELUM]!'}")
    print("=" * 78)


if __name__ == "__main__":
    grade_all()
