import pandas as pd
import os
import glob
import shutil
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter, column_index_from_string

# ============================================================
#  ✏️  MODIFICĂ DOAR ACEASTĂ VARIABILĂ ptru a schimba luna
# ============================================================++++++++++++
LUNA = 3
# ============================================================

PX_FACTOR = 8.96

def px(pixeli):
    return round(pixeli / PX_FACTOR, 2)

COL_F  = 6
COL_AK = 37


def set_column_widths(ws):
    ws.column_dimensions['A'].width = px(30)
    ws.column_dimensions['B'].width = px(50)
    ws.column_dimensions['C'].width = px(80)
    ws.column_dimensions['D'].width = px(200)
    ws.column_dimensions['E'].width = px(80)
    for col_idx in range(COL_F, COL_AK + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = px(20)
    ws.column_dimensions['AL'].width = px(50)
    for col_idx in range(39, 49):
        ws.column_dimensions[get_column_letter(col_idx)].width = px(30)
    ws.column_dimensions['AW'].width = px(150)
    ws.column_dimensions['AX'].width = px(100)


def find_col_by_header(df, possible_name):
    for col in df.columns:
        if str(col).strip().lower() == possible_name.strip().lower():
            return col
    return None


# ================================================================
# PASUL 1: Prelucrare fișiere speciale (pontaj soferi / atelier)
# ================================================================

def intreaba_fisiere_speciale(toate_fisierele):
    """
    Afișează lista fișierelor Excel din folder și cere utilizatorului
    să aleagă fișierul soferi și fișierul atelier de modificat.
    """
    # Exclude STPL, date_combinate și fișierele deja PontajV
    candidati = []
    for f in toate_fisierele:
        nume = os.path.splitext(f)[0].lower()
        if nume == 'stpl':
            continue
        if f.startswith('date_combinate_luna'):
            continue
        candidati.append(f)

    print(f"\n{'='*60}")
    print("FIȘIERE DISPONIBILE ÎN FOLDER:")
    print(f"{'='*60}")
    for i, f in enumerate(candidati, 1):
        print(f"  {i:>3}. {f}")
    print(f"{'='*60}")

    def alege_fisier_si_sheet(tip):
        # Alege fisierul
        while True:
            raspuns = input(f"\nIntroduceți NUMĂRUL fișierului '{tip}' de modificat (sau 0 pentru a sări): ").strip()
            if raspuns == '0':
                print(f"  ⏭ Fișier '{tip}' omis.")
                return None, None
            try:
                idx = int(raspuns) - 1
                if 0 <= idx < len(candidati):
                    ales = candidati[idx]
                    print(f"  ✅ Fișier ales: {ales}")
                    break
                else:
                    print(f"  ❌ Număr invalid. Introduceți un număr între 1 și {len(candidati)}.")
            except ValueError:
                print("  ❌ Introduceți un număr valid.")

        # Afiseaza sheet-urile si cere alegerea
        try:
            xl = pd.ExcelFile(ales)
            sheet_names = xl.sheet_names
        except Exception as e:
            print(f"  ❌ Eroare la citirea sheet-urilor: {e}")
            return ales, None

        print(f"\n  Sheet-uri disponibile în '{ales}':")
        for i, s in enumerate(sheet_names, 1):
            print(f"    {i:>3}. {s}")

        while True:
            raspuns = input(f"  Introduceți NUMĂRUL sheet-ului de modificat: ").strip()
            try:
                idx = int(raspuns) - 1
                if 0 <= idx < len(sheet_names):
                    sheet_ales = sheet_names[idx]
                    print(f"  ✅ Sheet ales: {sheet_ales}")
                    return ales, sheet_ales
                else:
                    print(f"  ❌ Număr invalid. Introduceți un număr între 1 și {len(sheet_names)}.")
            except ValueError:
                print("  ❌ Introduceți un număr valid.")

    print("\n>>> PASUL 1a: Alegeți fișierul și sheet-ul PONTAJ ȘOFERI de modificat:")
    soferi, soferi_sheet = alege_fisier_si_sheet("pontaj soferi")

    print("\n>>> PASUL 1b: Alegeți fișierul și sheet-ul PONTAJ ATELIER de modificat:")
    atelier, atelier_sheet = alege_fisier_si_sheet("pontaj atelier")

    return soferi, soferi_sheet, atelier, atelier_sheet


def prelucreaza_fisier_special(fisier_sursa, sheet_tinta, luna, tip=''):
    """
    Prelucrează un fișier special doar pe sheet-ul ales:
    1. Scoate merge cell
    2. Adaugă luna în celula Q4
    3. Mută coloana mărci pe C și coloana nume pe D
    4. Paste values pe AP (AL-AM) și AO (IF(AP>32,32,AP))
    5. Dacă tip='pontaj atelier': inversează coloanele A și B
    6. Salvează cu prefix PontajV
    """
    nume_fara_ext, ext = os.path.splitext(fisier_sursa)
    fisier_destinatie = f"PontajV{nume_fara_ext}.xlsx"

    print(f"\n  📝 Prelucrare: {fisier_sursa} (sheet: '{sheet_tinta}') → {fisier_destinatie}")

    # Copiază fișierul sursă
    shutil.copy2(fisier_sursa, fisier_destinatie)

    wb = load_workbook(fisier_destinatie)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]

        # Aplica modificarile DOAR pe sheet-ul ales
        if sheet_name != sheet_tinta:
            print(f"    Sheet: '{sheet_name}' ⏭ ignorat")
            continue

        print(f"    Sheet: '{sheet_name}' ✅ de modificat")

        # --------------------------------------------------
        # 1. Scoate merge cell (celulele libere rămân goale)
        # --------------------------------------------------
        merged_ranges = list(ws.merged_cells.ranges)
        for merged_range in merged_ranges:
            ws.unmerge_cells(str(merged_range))
        print(f"       ✅ Merge-uri eliminate: {len(merged_ranges)}")

        # --------------------------------------------------
        # 2. Adaugă luna în Q4
        # --------------------------------------------------
        ws['Q4'] = luna
        print(f"       ✅ Q4 = {luna}")

        # --------------------------------------------------
        # 3. Mută coloana cu mărci pe C și coloana cu nume pe D
        #    Caută în rândurile 6 și 7 celulele care conțin "Marc" și "Nume"
        # --------------------------------------------------
        max_row = ws.max_row
        col_marca = None
        col_nume  = None

        for row_idx in [6, 7]:
            for col_idx in range(1, ws.max_column + 1):
                val = ws.cell(row=row_idx, column=col_idx).value
                if val is not None:
                    val_str = str(val).strip().lower()
                    if 'marc' in val_str and col_marca is None:
                        col_marca = col_idx
                    if 'nume' in val_str and col_nume is None:
                        col_nume = col_idx

        print(f"       Coloana mărci găsită: {get_column_letter(col_marca) if col_marca else 'Negăsită'}")
        print(f"       Coloana nume găsită : {get_column_letter(col_nume)  if col_nume  else 'Negăsită'}")

        if col_marca is not None and col_nume is not None:
            # Salvează valorile tuturor coloanelor implicate înainte de orice scriere
            vals = {}
            for col in set([col_marca, col_nume, 3, 4]):
                vals[col] = [ws.cell(row=r, column=col).value for r in range(1, max_row + 1)]

            # Scrie marca pe C (col 3) și nume pe D (col 4)
            for r in range(1, max_row + 1):
                ws.cell(row=r, column=3).value = vals[col_marca][r - 1]
                ws.cell(row=r, column=4).value = vals[col_nume][r - 1]

            # Dacă originalele (col_marca / col_nume) nu erau C sau D,
            # pune acolo valorile care erau pe C și D (swap complet)
            coloane_originale = set([col_marca, col_nume]) - {3, 4}
            coloane_eliberate = set([3, 4]) - {col_marca, col_nume}

            # Distribuie valorile eliberate pe coloanele originale rămase goale
            perechi = list(zip(sorted(coloane_originale), sorted(coloane_eliberate)))
            for col_dest, col_src in perechi:
                for r in range(1, max_row + 1):
                    ws.cell(row=r, column=col_dest).value = vals[col_src][r - 1]

            # Golește coloanele originale dacă nu au primit nimic
            for col in coloane_originale:
                if col not in [p[0] for p in perechi]:
                    for r in range(1, max_row + 1):
                        ws.cell(row=r, column=col).value = None

            print(f"       ✅ Coloana mărci mutată pe C, coloana nume mutată pe D")
        else:
            print(f"       ⚠️  Nu s-au găsit ambele coloane (marc/nume) — C și D rămân neschimbate")

        # --------------------------------------------------
        # 4. Paste values pe AP (înlocuiește formula =AL-AM cu valoarea numerică)
        #    apoi copiază valorile din AP în AO (înlocuiește formula =IF(AP>32,32,AP))
        #    Echivalent Excel: Copy AP → Paste Values pe AP → Copy AP → Paste Values pe AO
        #    openpyxl nu evaluează formule, deci calculăm AP manual: AP = AL - AM
        #    unde AL = suma zilelor (F:T + V:AK), AM = 176 - (Zile_CO + Zile_BO) * 8
        # --------------------------------------------------
        col_ao = column_index_from_string('AO')  # 41
        col_ap = column_index_from_string('AP')  # 42
        col_f  = column_index_from_string('F')   # 6
        col_t  = column_index_from_string('T')   # 20
        col_v  = column_index_from_string('V')   # 22
        col_ak = column_index_from_string('AK')  # 37
        col_an = column_index_from_string('AN')  # 40 - Zile CO (formula =COUNTIF)
        col_at = column_index_from_string('AT')  # 46 - Zile BO (formula =COUNTIF)

        def to_float_safe(v):
            if v is None:
                return 0.0
            s = str(v).strip()
            if s.startswith('=') or s == '' or s.lower() == 'nan':
                return 0.0
            try:
                return float(s.replace(',', '.'))
            except:
                return 0.0  # CO, BO etc. = 0

        def count_if(ws, row_idx, col_start, col_end, text):
            """Echivalent COUNTIF - numara celulele cu valoarea text (case insensitive)"""
            return sum(
                1 for c in range(col_start, col_end + 1)
                if str(ws.cell(row=row_idx, column=c).value or '').strip().lower() == text.lower()
            )

        for row_idx in range(8, max_row + 1):
            marca = ws.cell(row=row_idx, column=3).value
            if marca is None:
                continue

            # AL = suma zilelor individuale (F:T + V:AK)
            ore_1_15  = sum(to_float_safe(ws.cell(row=row_idx, column=c).value)
                            for c in range(col_f, col_t + 1))
            ore_16_31 = sum(to_float_safe(ws.cell(row=row_idx, column=c).value)
                            for c in range(col_v, col_ak + 1))
            al = ore_1_15 + ore_16_31

            # AN = COUNTIF(F:AK, "co"), AT = COUNTIF(F:AK, "bo")
            zile_co = count_if(ws, row_idx, col_f, col_ak, 'co')
            zile_bo = count_if(ws, row_idx, col_f, col_ak, 'bo')
            # AM = 176 - (AN + AT) * 8
            am = 176.0 - (zile_co + zile_bo) * 8.0

            # AP = AL - AM  → paste values pe AP
            ap_val = al - am
            ws.cell(row=row_idx, column=col_ap).value = ap_val

            # AO = IF(AP > 32, 32, AP)  → paste values pe AO
            ao_val = 32.0 if ap_val > 32.0 else ap_val
            ao_val = max(0.0, ao_val)  # nu poate fi negativ
            ws.cell(row=row_idx, column=col_ao).value = round(ao_val, 2)

        print(f"       ✅ Paste values pe AP (AL-AM), paste values pe AO (IF(AP>32,32,AP))")

        # --------------------------------------------------
        # 5. Dacă e pontaj atelier: inversează coloanele A și B (swap complet)
        # --------------------------------------------------
        if tip == 'pontaj atelier':
            for row_idx in range(1, max_row + 1):
                val_a = ws.cell(row=row_idx, column=1).value
                val_b = ws.cell(row=row_idx, column=2).value
                ws.cell(row=row_idx, column=1).value = val_b
                ws.cell(row=row_idx, column=2).value = val_a
            print(f"       ✅ Coloanele A și B au fost inversate (pontaj atelier)")

    wb.save(fisier_destinatie)
    print(f"    💾 Salvat: {fisier_destinatie}")
    return fisier_destinatie


def prelucrare_fisiere_speciale(toate_fisierele, luna):
    """Întreabă utilizatorul care sunt fișierele speciale și le prelucrează."""
    soferi, soferi_sheet, atelier, atelier_sheet = intreaba_fisiere_speciale(toate_fisierele)

    fisiere_noi = []
    fisiere_de_exclus = []

    for fisier, sheet, tip in [(soferi, soferi_sheet, 'pontaj soferi'),
                                (atelier, atelier_sheet, 'pontaj atelier')]:
        if fisier and sheet:
            print(f"\n{'='*50}")
            print(f"🔧 Prelucrare fișier special ({tip}): {fisier} / sheet: '{sheet}'")
            print(f"{'='*50}")
            fisier_nou = prelucreaza_fisier_special(fisier, sheet, luna, tip)
            fisiere_noi.append(fisier_nou)
            fisiere_de_exclus.append(fisier)
        else:
            print(f"ℹ️  Fișier '{tip}' omis, nu se prelucrează.")

    return fisiere_noi, fisiere_de_exclus


# ================================================================
# PASUL 2: Combinare fișiere
# ================================================================

def combine_excel_files():

    current_dir = os.getcwd()
    print(f"Folder curent: {current_dir}")
    print(f"🗓️  Luna selectată: {LUNA}")

    # Obține toate fișierele Excel
    toate_fisierele = glob.glob("*.xlsx") + glob.glob("*.xls") + glob.glob("*.xlsm")
    if not toate_fisierele:
        all_files = os.listdir()
        toate_fisierele = [f for f in all_files if f.lower().endswith(('.xlsx', '.xls', '.xlsm'))]

    # Identifică și exclude fișierul STPL
    stpl_file = None
    fisiere_fara_stpl = []
    for f in toate_fisierele:
        nume_no_ext = os.path.splitext(f)[0].upper()
        # Exclude STPL
        if nume_no_ext == 'STPL':
            stpl_file = f
        # Exclude fișierul output generat de acest script
        elif f.startswith('date_combinate_luna'):
            print(f"ℹ️  Exclus fișier output anterior: {f}")
        else:
            fisiere_fara_stpl.append(f)

    if stpl_file:
        print(f"📄 Fișier STPL identificat: {stpl_file}")
    else:
        print("⚠️  Fișierul STPL nu a fost găsit în folder!")

    # -------------------------------------------------------
    # PASUL 1: Prelucrare fișiere speciale
    # -------------------------------------------------------
    print(f"\n{'🔧' * 20}")
    print("PASUL 1: PRELUCRARE FIȘIERE SPECIALE")
    print(f"{'🔧' * 20}")

    fisiere_noi, fisiere_de_exclus = prelucrare_fisiere_speciale(fisiere_fara_stpl, LUNA)

    # Construiește lista finală de fișiere pentru combinare:
    # - exclude originalele alese pentru modificare (soferi/atelier)
    # - exclude versiunile PontajV generate în run-ul ANTERIOR pentru aceleași fișiere
    #   (vor fi înlocuite cu cele nou generate în acest run)
    # - include TOATE celelalte fișiere, inclusiv PontajV3 existente

    # Numele fișierelor PontajV care vor fi generate în acest run
    fisiere_pontajv_noi_nume = [os.path.basename(f) for f in fisiere_noi]

    # Versiunile vechi ale acelorași fișiere PontajV (dacă existau deja din run anterior)
    fisiere_pontajv_vechi = [f for f in fisiere_fara_stpl
                             if os.path.basename(f) in fisiere_pontajv_noi_nume]

    excel_files = []
    for f in fisiere_fara_stpl:
        if f in fisiere_de_exclus:
            continue  # sare peste originalele speciale (soferi/atelier)
        if f in fisiere_pontajv_vechi:
            continue  # sare peste versiunea veche PontajV (înlocuită de cea nouă)
        excel_files.append(f)

    # Adaugă fișierele PontajV nou generate
    excel_files += fisiere_noi

    # -------------------------------------------------------
    # PASUL 2: Combinare
    # -------------------------------------------------------
    print(f"\n{'🚀' * 20}")
    print("PASUL 2: COMBINARE FIȘIERE")
    print(f"{'🚀' * 20}")

    # Pauză pentru a ne asigura că fișierele PontajV sunt complet scrise pe disc
    import time
    time.sleep(2)
    print("⏳ Pauză 2 secunde — fișierele PontajV sunt gata.")

    combined_data = []
    antet = None
    extras_per_fisier = {}

    print(f"\nFișiere de procesat ({len(excel_files)}):")
    for file in excel_files:
        print(f"  - {file}")

    print(f"\nÎncep procesarea pentru LUNA {LUNA}...")

    for file in excel_files:
        print(f"\n{'='*50}")
        print(f"Procesez fișierul: {file}")
        print(f"{'='*50}")

        extras_per_fisier[file] = []

        try:
            xl_file = pd.ExcelFile(file)
            print(f"Sheet-uri găsite: {xl_file.sheet_names}")

            for sheet_name in xl_file.sheet_names:
                try:
                    print(f"\n  🔍 Verific sheet: '{sheet_name}'")

                    q4_value = pd.read_excel(
                        file, sheet_name=sheet_name,
                        header=None, nrows=4, usecols="Q",
                        engine='openpyxl'
                    )

                    if not q4_value.empty and len(q4_value) >= 4:
                        cell_value = q4_value.iloc[3, 0]
                        print(f"    Valoarea din Q4: {cell_value}")

                        if (cell_value == LUNA or
                            str(cell_value).strip() == str(LUNA) or
                            (isinstance(cell_value, float) and cell_value == float(LUNA))):

                            print(f"    ✅ CONDITIE ÎNDEPLINITĂ - Q4 = {LUNA}")

                            try:
                                if antet is None:
                                    antet_df = pd.read_excel(
                                        file, sheet_name=sheet_name,
                                        header=None, skiprows=6, nrows=1,
                                        engine='openpyxl'
                                    )
                                    antet = antet_df.iloc[0].tolist()
                                    while len(antet) < 48:
                                        antet.append('')
                                    antet = antet[:48]
                                    antet.append('Fisier_Sursa')
                                    antet.append('Sheet_Sursa')
                                    print(f"    📋 Antet preluat: {antet[:5]}...")

                                data = pd.read_excel(
                                    file, sheet_name=sheet_name,
                                    header=None, skiprows=7,
                                    engine='openpyxl'
                                )

                                data_clean = data.dropna(how='all').copy()

                                if not data_clean.empty:
                                    data_clean.columns = range(data_clean.shape[1])
                                    for col_idx in range(data_clean.shape[1], 48):
                                        data_clean[col_idx] = ''
                                    data_clean = data_clean.iloc[:, :48]
                                    data_clean[48] = file
                                    data_clean[49] = sheet_name

                                    combined_data.append(data_clean)
                                    nr_sal = len(data_clean)
                                    extras_per_fisier[file].append({
                                        'sheet': sheet_name,
                                        'salariati': nr_sal
                                    })
                                    print(f"    ✅ Adăugat {nr_sal} salariați")
                                else:
                                    print(f"    ⚠ Nu există date de la rândul 8")

                            except Exception as e:
                                print(f"    ❌ Eroare la citirea datelor: {e}")
                        else:
                            print(f"    ⏭ SKIP - Q4 = {cell_value} (altă lună)")
                    else:
                        print(f"    ❌ Celula Q4 nu există sau este goală")

                except Exception as e:
                    print(f"    ❌ Eroare la procesarea sheet-ului '{sheet_name}': {e}")

        except Exception as e:
            print(f"❌ Eroare la deschiderea fișierului {file}: {e}")

    # ----------------------------------------------------------------
    # Construire raport
    # ----------------------------------------------------------------
    raport_rows = []
    raport_meta = []

    for file, sheets_extrase in extras_per_fisier.items():
        nr_sheets = len(sheets_extrase)
        total_sal = sum(s['salariati'] for s in sheets_extrase)
        sheet_nume = sheets_extrase[0]['sheet'] if nr_sheets == 1 else (', '.join(s['sheet'] for s in sheets_extrase) if nr_sheets > 1 else '')

        if nr_sheets == 0:
            status_fisier = '❌ Niciun sheet extras'
            tip_fisier    = 'fisier_rosu'
        elif nr_sheets == 1:
            status_fisier = '✅ 1 sheet extras'
            tip_fisier    = 'fisier_verde'
        else:
            status_fisier = f'⚠️ {nr_sheets} sheet-uri extrase (verificați!)'
            tip_fisier    = 'fisier_galben'

        raport_rows.append({
            'Fisier': file,
            'Sheet': sheet_nume,
            'Status': status_fisier,
            '_': '',
            'Salariati Extrasi': total_sal if nr_sheets > 0 else ''
        })
        raport_meta.append(tip_fisier)

    # ----------------------------------------------------------------
    # Comparație cu STPL
    # ----------------------------------------------------------------
    diferente_ore_rows   = []
    diferente_prime_rows = []

    if stpl_file and combined_data:
        print(f"\n{'='*50}")
        print(f"Comparație cu {stpl_file}...")
        print(f"{'='*50}")

        try:
            stpl_df = pd.read_excel(stpl_file, header=0, engine='openpyxl')
            stpl_df.columns = [str(c).strip() for c in stpl_df.columns]

            col_marca_stpl = find_col_by_header(stpl_df, 'MARCA')
            col_ore_stpl   = find_col_by_header(stpl_df, 'Ore suplimentare')
            col_prime_stpl = find_col_by_header(stpl_df, 'Prime / Val. CINGR')
            # Caută coloanele de nume și prenume în STPL (diverse variante posibile)
            col_nume_stpl    = (find_col_by_header(stpl_df, 'NUME') or
                                find_col_by_header(stpl_df, 'Nume') or
                                find_col_by_header(stpl_df, 'ANGAJAT') or
                                find_col_by_header(stpl_df, 'Angajat'))
            col_prenume_stpl = (find_col_by_header(stpl_df, 'PRENUME') or
                                find_col_by_header(stpl_df, 'Prenume'))
            # Dacă există coloană combinată, o folosim direct
            col_nume_complet_stpl = (find_col_by_header(stpl_df, 'NUME PRENUME') or
                                     find_col_by_header(stpl_df, 'Nume Prenume') or
                                     find_col_by_header(stpl_df, 'NUME SI PRENUME') or
                                     find_col_by_header(stpl_df, 'Nume si Prenume'))

            print(f"  STPL - Marcă: {col_marca_stpl} | Ore: {col_ore_stpl} | Prime: {col_prime_stpl} | Nume: {col_nume_stpl}")

            if col_marca_stpl is not None:
                final_data = pd.concat(combined_data, ignore_index=True)
                gen_df = final_data.copy()
                if antet:
                    antet_cols = antet[:gen_df.shape[1]]
                    gen_df.columns = [str(antet_cols[i]) if i < len(antet_cols) else str(i)
                                      for i in range(gen_df.shape[1])]
                gen_df.columns = [str(c).strip() for c in gen_df.columns]

                col_marca_gen = find_col_by_header(gen_df, 'Marcă') or find_col_by_header(gen_df, 'Marca')
                # Ore suplimentare sunt pe indexul pozițional 40 (coloana AO, a 41-a coloană)
                # IMPORTANT: nu folosim numele coloanei (există duplicate 'Ore supl')
                # ci indexul pozițional direct prin iloc
                IDX_ORE_GEN = 40
                col_prime_gen = find_col_by_header(gen_df, 'PRIME')

                print(f"  GENERAT - Marcă: {col_marca_gen} | Ore idx: {IDX_ORE_GEN} ({gen_df.columns[IDX_ORE_GEN]}) | Prime: {col_prime_gen}")

                if col_marca_gen is not None:
                    def to_num(val):
                        """Convertește valoarea la float; None, gol sau 'nan' → 0.0"""
                        if val is None:
                            return 0.0
                        s = str(val).replace(',', '.').strip()
                        if s in ('', 'nan', 'none', '-'):
                            return 0.0
                        try:
                            return float(s)
                        except:
                            return 0.0

                    stpl_df['_key'] = stpl_df[col_marca_stpl].astype(str).str.strip()
                    gen_df['_key']  = gen_df[col_marca_gen].astype(str).str.strip()

                    stpl_valid = stpl_df[~stpl_df['_key'].isin(['', 'nan'])]
                    gen_valid  = gen_df[~gen_df['_key'].isin(['', 'nan'])].reset_index(drop=True)

                    stpl_dict = {}
                    for _, row in stpl_valid.iterrows():
                        m = row['_key']
                        # Construieste numele complet din STPL (nume + prenume)
                        if col_nume_complet_stpl:
                            v = str(row[col_nume_complet_stpl]).strip()
                            nume_stpl = v if v not in ('', 'nan', 'None') else ''
                        else:
                            parts = []
                            if col_nume_stpl:
                                v = str(row[col_nume_stpl]).strip()
                                if v not in ('', 'nan', 'None'):
                                    parts.append(v)
                            if col_prenume_stpl:
                                v = str(row[col_prenume_stpl]).strip()
                                if v not in ('', 'nan', 'None'):
                                    parts.append(v)
                            nume_stpl = ' '.join(parts)
                        stpl_dict[m] = {
                            'ore':   to_num(row[col_ore_stpl])   if col_ore_stpl   else 0.0,
                            'prime': to_num(row[col_prime_stpl]) if col_prime_stpl else 0.0,
                            'nume':  nume_stpl
                        }

                    gen_dict = {}
                    for i in range(len(gen_valid)):
                        m     = gen_valid['_key'].iat[i]
                        # Folosim iloc pentru a evita problema coloanelor duplicate cu același nume
                        ore   = to_num(gen_valid.iloc[i, IDX_ORE_GEN]) if gen_valid.shape[1] > IDX_ORE_GEN else 0.0
                        prime = to_num(gen_valid[col_prime_gen].iat[i]) if col_prime_gen else 0.0
                        # Numele salariatului este pe indexul pozițional 3 (col D)
                        nume = str(gen_valid.iloc[i, 3]).strip() if gen_valid.shape[1] > 3 else ''
                        if nume in ('', 'nan', 'None'):
                            nume = ''
                        # Fisier_Sursa = col 48, Sheet_Sursa = col 49
                        fisier_sursa = str(gen_valid.iloc[i, 48]).strip() if gen_valid.shape[1] > 48 else ''
                        if fisier_sursa in ('', 'nan', 'None'): fisier_sursa = ''
                        sheet_sursa = str(gen_valid.iloc[i, 49]).strip() if gen_valid.shape[1] > 49 else ''
                        if sheet_sursa in ('', 'nan', 'None'): sheet_sursa = ''
                        if m in gen_dict:
                            gen_dict[m]['ore']   += ore
                            gen_dict[m]['prime'] += prime
                        else:
                            gen_dict[m] = {'ore': ore, 'prime': prime, 'nume': nume,
                                           'fisier': fisier_sursa, 'sheet': sheet_sursa}

                    for marca in sorted(set(stpl_dict) | set(gen_dict), key=lambda x: str(x)):
                        s_ore   = stpl_dict.get(marca, {}).get('ore',   0.0)
                        s_prime = stpl_dict.get(marca, {}).get('prime', 0.0)
                        g_ore   = gen_dict.get(marca,  {}).get('ore',   0.0)
                        g_prime = gen_dict.get(marca,  {}).get('prime', 0.0)
                        d_ore   = round(g_ore   - s_ore,   2)
                        d_prime = round(g_prime - s_prime, 2)

                        # Observații ore
                        if marca not in stpl_dict:
                            obs_ore = '⚠️ Lipsește din STPL'
                        elif marca not in gen_dict:
                            obs_ore = '⚠️ Lipsește din fișierul generat'
                        elif d_ore != 0:
                            obs_ore = '❌ Diferențe găsite'
                        else:
                            obs_ore = '✅ Identic'

                        # Observații prime
                        if marca not in stpl_dict:
                            obs_prime = '⚠️ Lipsește din STPL'
                        elif marca not in gen_dict:
                            obs_prime = '⚠️ Lipsește din fișierul generat'
                        elif d_prime != 0:
                            obs_prime = '❌ Diferențe găsite'
                        else:
                            obs_prime = '✅ Identic'

                        diferente_ore_rows.append({
                            'Marcă':             marca,
                            'Nume':              gen_dict.get(marca, {}).get('nume', '') or stpl_dict.get(marca, {}).get('nume', ''),
                            'Ore supl. STPL':    s_ore,
                            'Ore supl. Generat': g_ore,
                            'Diferență Ore':     d_ore,
                            'Observații':        obs_ore,
                            'Fisier_Sursa':      gen_dict.get(marca, {}).get('fisier', ''),
                            'Sheet_Sursa':       gen_dict.get(marca, {}).get('sheet', ''),
                        })

                        DIVIZOR_NET = 1.709268293
                        s_prime_net = round(s_prime / DIVIZOR_NET, 2) if s_prime else 0.0
                        d_prime_net = round(g_prime - s_prime_net, 2)

                        # Observații prime recalculate pe net cu toleranță ±50
                        if marca not in stpl_dict:
                            obs_prime = '⚠️ Lipsește din STPL'
                        elif marca not in gen_dict:
                            obs_prime = '⚠️ Lipsește din fișierul generat'
                        elif -50 <= d_prime_net <= 50:
                            obs_prime = '✅ Identic'
                        else:
                            obs_prime = '❌ Diferențe găsite'

                        diferente_prime_rows.append({
                            'Marcă':              marca,
                            'Nume':               gen_dict.get(marca, {}).get('nume', '') or stpl_dict.get(marca, {}).get('nume', ''),
                            'Prime STPL brut':    s_prime,
                            'Prime STPL net':     s_prime_net,
                            'Prime Generat':      g_prime,
                            'Diferență Prime':    d_prime_net,
                            'Observații':         obs_prime,
                            'Fisier_Sursa':       gen_dict.get(marca, {}).get('fisier', ''),
                            'Sheet_Sursa':        gen_dict.get(marca, {}).get('sheet', ''),
                        })

        except Exception as e:
            print(f"❌ Eroare comparație STPL: {e}")

    # ----------------------------------------------------------------
    # Salvare Excel cu 4 sheet-uri
    # ----------------------------------------------------------------
    output_file = f"date_combinate_luna{LUNA}.xlsx"

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:

        if combined_data:
            final_data = pd.concat(combined_data, ignore_index=True)
            if antet is not None:
                antet_df = pd.DataFrame([antet], columns=range(len(antet)))
                for col_idx in range(len(antet), final_data.shape[1]):
                    antet_df[col_idx] = ''
                for col_idx in range(final_data.shape[1], len(antet)):
                    final_data[col_idx] = ''
                final_cu_antet = pd.concat([antet_df, final_data], ignore_index=True)
            else:
                final_cu_antet = final_data
            final_cu_antet.to_excel(writer, sheet_name='Pontaje_combinate', index=False, header=False)
        else:
            pd.DataFrame([['Nu s-au găsit date pentru luna selectată']]).to_excel(
                writer, sheet_name='Pontaje_combinate', index=False, header=False
            )

        raport_df = pd.DataFrame(raport_rows)
        raport_df.to_excel(writer, sheet_name='Raport', index=False)

        # Ordine sortare observații: Diferențe găsite, Lipsește din generat, Lipsește din STPL, Identic
        _ord_obs = {
            '❌ Diferențe găsite':           0,
            '⚠️ Lipsește din fișierul generat': 1,
            '⚠️ Lipsește din STPL':          2,
            '✅ Identic':                    3,
        }

        if diferente_ore_rows:
            df_ore = pd.DataFrame(diferente_ore_rows)
            df_ore['_sort'] = df_ore['Observații'].map(lambda x: _ord_obs.get(x, 9))
            df_ore = df_ore.sort_values('_sort').drop(columns=['_sort']).reset_index(drop=True)
            df_ore.to_excel(writer, sheet_name='Comparatie Ore Supl', index=False)
        else:
            pd.DataFrame([['Nu s-a putut efectua comparația Ore Suplimentare cu STPL']]).to_excel(
                writer, sheet_name='Comparatie Ore Supl', index=False, header=False
            )

        if diferente_prime_rows:
            df_prime = pd.DataFrame(diferente_prime_rows)
            df_prime['_sort'] = df_prime['Observații'].map(lambda x: _ord_obs.get(x, 9))
            df_prime = df_prime.sort_values('_sort').drop(columns=['_sort']).reset_index(drop=True)
            df_prime.to_excel(writer, sheet_name='Comparatie Prime', index=False)
        else:
            pd.DataFrame([['Nu s-a putut efectua comparația Prime cu STPL']]).to_excel(
                writer, sheet_name='Comparatie Prime', index=False, header=False
            )

    # ----------------------------------------------------------------
    # Formatare
    # ----------------------------------------------------------------
    wb = load_workbook(output_file)
    thin_side = Side(style='thin')

    def border():
        return Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Sheet Date
    ws_date = wb['Pontaje_combinate']
    if antet is not None and combined_data:
        antet_fill = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
        antet_font = Font(color="FFFFFF", bold=True, size=8)
        for cell in ws_date[1]:
            cell.fill      = antet_fill
            cell.font      = antet_font
            cell.border    = border()
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws_date.row_dimensions[1].height = px(50)

    small_font = Font(size=8)
    for row in ws_date.iter_rows(min_row=2, max_row=ws_date.max_row,
                                  min_col=COL_F, max_col=COL_AK):
        for cell in row:
            cell.font = small_font

    set_column_widths(ws_date)

    # Sheet Raport
    ws_rap = wb['Raport']
    rosu_fill   = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    verde_fill  = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    galben_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    sheet_fill  = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    header_fill = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
    rosu_font   = Font(color="9C0006", bold=True)
    verde_font  = Font(color="276221", bold=True)
    galben_font = Font(color="7D5A00", bold=True)
    sheet_font  = Font(color="444444", italic=True)
    header_font = Font(color="FFFFFF", bold=True)

    for cell in ws_rap[1]:
        cell.fill = header_fill; cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = border()
    ws_rap.row_dimensions[1].height = 22

    for row, tip in zip(ws_rap.iter_rows(min_row=2, max_row=ws_rap.max_row), raport_meta):
        if tip == 'fisier_rosu':
            fill, font = rosu_fill, rosu_font
        elif tip == 'fisier_verde':
            fill, font = verde_fill, verde_font
        elif tip == 'fisier_galben':
            fill, font = galben_fill, galben_font
        else:
            fill, font = sheet_fill, sheet_font
        for cell in row:
            cell.fill = fill; cell.font = font
            cell.border = border()
            cell.alignment = Alignment(vertical='center', wrap_text=True)
        row[4].alignment = Alignment(horizontal='center', vertical='center')
        ws_rap.row_dimensions[row[0].row].height = 18

    ws_rap.column_dimensions['A'].width = 40
    ws_rap.column_dimensions['B'].width = 28
    ws_rap.column_dimensions['C'].width = 38
    ws_rap.column_dimensions['D'].width = 4
    ws_rap.column_dimensions['E'].width = 20

    # Sheet Comparatie Ore Supl
    if diferente_ore_rows:
        ws_ore = wb['Comparatie Ore Supl']
        rosu_dif  = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        verde_dif = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        gri_dif   = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

        for cell in ws_ore[1]:
            cell.fill = header_fill; cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = border()
        ws_ore.row_dimensions[1].height = 22

        for row in ws_ore.iter_rows(min_row=2, max_row=ws_ore.max_row):
            obs = str(row[5].value) if row[5].value else ''
            fill = verde_dif if '✅' in obs else (rosu_dif if '❌' in obs else gri_dif)
            for cell in row:
                cell.fill = fill; cell.border = border()
                cell.alignment = Alignment(vertical='center', horizontal='center')
            row[0].alignment = Alignment(vertical='center', horizontal='left')
            row[1].alignment = Alignment(vertical='center', horizontal='left')
            row[5].alignment = Alignment(vertical='center', horizontal='left')
            ws_ore.row_dimensions[row[0].row].height = 16

        ws_ore.column_dimensions['A'].width = 15
        ws_ore.column_dimensions['B'].width = 28
        ws_ore.column_dimensions['C'].width = 18
        ws_ore.column_dimensions['D'].width = 20
        ws_ore.column_dimensions['E'].width = 16
        ws_ore.column_dimensions['F'].width = 35
        ws_ore.column_dimensions['G'].width = 40
        ws_ore.column_dimensions['H'].width = 20

    # Sheet Comparatie Prime
    if diferente_prime_rows:
        ws_prime = wb['Comparatie Prime']
        rosu_dif  = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        verde_dif = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        gri_dif   = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

        for cell in ws_prime[1]:
            cell.fill = header_fill; cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = border()
        ws_prime.row_dimensions[1].height = 22

        for row in ws_prime.iter_rows(min_row=2, max_row=ws_prime.max_row):
            obs = str(row[6].value) if row[6].value else ''
            fill = verde_dif if '✅' in obs else (rosu_dif if '❌' in obs else gri_dif)
            for cell in row:
                cell.fill = fill; cell.border = border()
                cell.alignment = Alignment(vertical='center', horizontal='center')
            row[0].alignment = Alignment(vertical='center', horizontal='left')
            row[1].alignment = Alignment(vertical='center', horizontal='left')
            row[6].alignment = Alignment(vertical='center', horizontal='left')
            ws_prime.row_dimensions[row[0].row].height = 16

        ws_prime.column_dimensions['A'].width = 15
        ws_prime.column_dimensions['B'].width = 28
        ws_prime.column_dimensions['C'].width = 18
        ws_prime.column_dimensions['D'].width = 18
        ws_prime.column_dimensions['E'].width = 20
        ws_prime.column_dimensions['F'].width = 16
        ws_prime.column_dimensions['G'].width = 35
        ws_prime.column_dimensions['H'].width = 40
        ws_prime.column_dimensions['I'].width = 20

    wb.save(output_file)

    # ----------------------------------------------------------------
    # Sumar consolă
    # ----------------------------------------------------------------
    nr_rosii   = sum(1 for t in raport_meta if t == 'fisier_rosu')
    nr_verzi   = sum(1 for t in raport_meta if t == 'fisier_verde')
    nr_galbeni = sum(1 for t in raport_meta if t == 'fisier_galben')
    total_sal  = sum(s['salariati'] for sheets in extras_per_fisier.values() for s in sheets)

    print(f"\n{'='*60}")
    print(f"✅ REZULTAT FINAL - LUNA {LUNA}")
    print(f"{'='*60}")
    print(f"📁 Fișier salvat                    : {output_file}")
    print(f"🔴 Fișiere fără niciun sheet extras : {nr_rosii}")
    print(f"🟢 Fișiere cu 1 sheet extras        : {nr_verzi}")
    print(f"🟡 Fișiere cu mai multe sheet-uri   : {nr_galbeni} (atenționare)")
    print(f"👥 Total salariați extrași           : {total_sal}")
    if diferente_ore_rows or diferente_prime_rows:
        nr_ok_ore  = sum(1 for r in diferente_ore_rows   if '✅' in r['Observații'])
        nr_dif_ore = sum(1 for r in diferente_ore_rows   if '❌' in r['Observații'])
        nr_lip_ore = sum(1 for r in diferente_ore_rows   if '⚠️' in r['Observații'])
        nr_ok_pr   = sum(1 for r in diferente_prime_rows if '✅' in r['Observații'])
        nr_dif_pr  = sum(1 for r in diferente_prime_rows if '❌' in r['Observații'])
        nr_lip_pr  = sum(1 for r in diferente_prime_rows if '⚠️' in r['Observații'])
        print(f"\n📊 Comparație STPL — Ore Suplimentare:")
        print(f"   ✅ Identici  : {nr_ok_ore}")
        print(f"   ❌ Diferențe : {nr_dif_ore}")
        print(f"   ⚠️  Lipsesc   : {nr_lip_ore}")
        print(f"\n📊 Comparație STPL — Prime:")
        print(f"   ✅ Identici  : {nr_ok_pr}")
        print(f"   ❌ Diferențe : {nr_dif_pr}")
        print(f"   ⚠️  Lipsesc   : {nr_lip_pr}")


def debug_files():
    current_dir = os.getcwd()
    print(f"📁 Folder curent: {current_dir}")
    all_files = os.listdir()
    excel_files = [f for f in all_files if f.lower().endswith(('.xlsx', '.xls', '.xlsm'))]
    print(f"\n📊 Fișiere Excel găsite ({len(excel_files)}):")
    for file in excel_files:
        file_size = os.path.getsize(file) / 1024
        print(f"  - {file} ({file_size:.1f} KB)")
        try:
            xl = pd.ExcelFile(file)
            print(f"    Sheet-uri: {xl.sheet_names}")
        except Exception as e:
            print(f"    ❌ Eroare la deschidere: {e}")


if __name__ == "__main__":
    print("🔍 DEBUG - Analiză folder...")
    debug_files()
    print(f"\n{'🔧' * 20}")
    print(f"LUNA {LUNA} — START")
    print(f"{'🔧' * 20}\n")
    combine_excel_files()
