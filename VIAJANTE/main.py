from tkinter import *
from tkinter import ttk
from tkinter import Canvas
from tkinter import messagebox
from PIL import Image, ImageTk
from DB import completar_informacoes, consolidar_dados, Processar_Demandas, limpar_erros, obter_erros, adicionar_erro, calcular_saturacao_manual, exportar_saturacao_manual, desenhar_caminhoes
import pandas as pd
import re
import os
import sys
import threading


#------------------------------- COMERNTS --------------------------------- \\

# 800012939/20812 Edcha - Viajante novo calcula volume da funilaria. Exemplo, edscha do viajante novo saiu volume maior do que do acionamento antigo porque esse ultimo não calculava o volume da funilaria. 
#522705650 Mareli (1097/1092) - Viajante novo calcula mas o antigo não calculava, por isso o volume do viajante novo saiu maior do que do antigo.


def resource_path(relative_path):
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), relative_path)

import warnings # <-- 1. Import the library

# 2. Add these lines to ignore the specific warnings from the Excel reader
warnings.filterwarnings(
    "ignore",
    category=UserWarning,
    message=".*OLE2.*"
)
warnings.filterwarnings(
    "ignore",
    category=UserWarning,
    message=".*CODEPAGE.*"
)
warnings.filterwarnings(
    "ignore",
    message="^WARNING .*" # Hides the file size warnings which don't have a category
)

# Always resolve paths relative to the exe's location (or source root), never os.getcwd()
if getattr(sys, 'frozen', False):
    _mod = os.path.basename(os.path.dirname(os.path.abspath(__file__)))
    caminho_base = os.path.join(os.path.dirname(sys.executable), _mod)
else:
    caminho_base = os.path.dirname(os.path.abspath(__file__))

# BD (VEÍCULOS, FLUXO, ...) lives in one shared top-level folder used by
# every module — see common/bd_path.py.
if not getattr(sys, 'frozen', False):
    _repo_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    if _repo_root not in sys.path:
        sys.path.insert(0, _repo_root)
from common.bd_path import get_bd_dir
caminho_bd = get_bd_dir()
# --- START: Global variables for filtering ---
# Stores the complete, unfiltered data from the Treeview
original_tree_data = []
# A dictionary to hold the filter Combobox widgets
filter_widgets = {}
# --- END: Global variables ---


# ------------------- carregar veículos dinâmicos -------------------
def load_veiculos(caminho_bd):
    possible_files = [
        os.path.join(caminho_bd, "VEÍCULOS.xlsx"),
        os.path.join(caminho_bd, "VEICULOS.xlsx"),
        os.path.join(caminho_bd, "Veiculos.xlsx"),
        os.path.join(caminho_bd, "VEICULOS.xls")
    ]
    for fpath in possible_files:
        if os.path.exists(fpath):
            try:
                df_veh = pd.read_excel(fpath, sheet_name=0, dtype=str)  # read as str to be safe
                # normalize column names (case-insensitive)
                cols = {c.strip().upper(): c for c in df_veh.columns}
                # find code column (prefer "COD VEICULO" or similar)
                code_col = None
                desc_col = None
                for key_upper, orig in cols.items():
                    if "COD" in key_upper and "VEIC" in key_upper:
                        code_col = orig
                    if "DESCR" in key_upper or "DESC" in key_upper:
                        desc_col = orig
                # fallback: use first column as code and second (or next) as desc
                if code_col is None and len(df_veh.columns) >= 1:
                    code_col = df_veh.columns[0]
                if desc_col is None and len(df_veh.columns) >= 2:
                    # try second column
                    desc_col = df_veh.columns[1]
                if code_col is None or desc_col is None:
                    # can't map properly from this file
                    continue
                veic_map = {}
                for _, r in df_veh.iterrows():
                    desc = str(r.get(desc_col, "")).strip()
                    code_raw = r.get(code_col, "")
                    # try to convert code to int if possible, else keep as string
                    try:
                        code = int(float(str(code_raw).strip()))
                    except Exception:
                        code = str(code_raw).strip()
                    if desc:
                        # store only the original description as display key
                        if desc not in veic_map:
                            veic_map[desc] = code
                if veic_map:
                    return veic_map
            except Exception as e:
                print(f"[WARN] Could not read vehicles file {fpath}: {e}")
    # If we get here, no good file found
    return None

# Keep your original static mapping as a fallback so behavior remains unchanged if file is missing.
_FALLBACK_VEICULOS_DISPLAY = {
    'BIG SIDER': 6, 'BITREM': 7, 'CARRETA': 4, 'CARRETA LINE HAUL': 14,
    'CARRETA REBAIXADA': 9, 'CTNR 20': 15, 'CTNR 40': 16, 'FIORINO': 11,
    'RODOTREM': 8, 'TRUCK 3M': 3, 'TRUCK 3M ALONGADO': 18, 'TRUCK 3M PLUS': 13,
    'TRUCK ALONGADO': 17, 'TRUCK VIAGEM': 2, 'TRUCK VIAGEM PLUS': 12, 'VAN': 10,
    'VANDERLEA': 5, 'VEÍCULO 3/4': 1, 'TRUCK SIDER': 2
}

# load display dict (used for labels) and build lookup dict (case-insensitive) used for mapping
veiculos_display = load_veiculos(caminho_bd) or _FALLBACK_VEICULOS_DISPLAY
# build lookup dict (includes uppercase keys for robustness)
veiculos_lookup = {}
for k, v in veiculos_display.items():
    veiculos_lookup[k] = v
    veiculos_lookup[k.upper()] = v
# ------------------------------------------------------------------


def show_temporary_message(master, title, mensagem, kind="info", timeout=10000):
    try:
        top = Toplevel(master)
        top.title(title)
        top.transient(master)
        top.attributes("-topmost", True)
        top.resizable(False, False)

        # Compact frame to mimic the native messagebox layout
        frm = Frame(top, padx=12, pady=8)
        frm.pack(fill=BOTH, expand=True)

        # Use a simple Label with wraplength to resemble messagebox text
        lbl = Label(frm, text=mensagem, justify=LEFT, anchor='w', wraplength=420)
        lbl.pack(fill=BOTH, expand=True)

        # Button frame to center the OK button similar to messagebox
        btn_frm = Frame(frm)
        btn_frm.pack(fill=X, pady=(8, 0))
        btn = Button(btn_frm, text="OK", width=10, command=top.destroy)
        btn.pack(side=RIGHT)

        # center relative to master if possible
        try:
            top.update_idletasks()
            mw = master.winfo_width()
            mh = master.winfo_height()
            mx = master.winfo_rootx()
            my = master.winfo_rooty()
            w = top.winfo_width()
            h = top.winfo_height()
            x = mx + (mw // 2) - (w // 2)
            y = my + (mh // 2) - (h // 2)
            top.geometry(f"+{x}+{y}")
        except Exception:
            pass

        top.after(timeout, top.destroy)
    except Exception:
        # fallback to blocking messagebox
        if kind == "warning":
            messagebox.showwarning(title, mensagem)
        else:
            messagebox.showinfo(title, mensagem)



def get_vehicle_code(nome_veiculo):
    """
    Robust lookup: try exact name, stripped, upper-case, and finally fallback to None.
    Uses veiculos_lookup (built from the display mapping).
    """
    if nome_veiculo is None:
        return None
    s = str(nome_veiculo).strip()
    if s in veiculos_lookup:
        return veiculos_lookup[s]
    su = s.upper()
    if su in veiculos_lookup:
        return veiculos_lookup[su]
    return None


def normalizar_codigos(campo):
    if pd.isna(campo):
        return []
    return [c.strip() for c in re.split(r'\s*,\s*', str(campo).strip()) if c.strip()]


def input_demanda(cod_destinos, use_all_codes=False, sheet_name=None, use_manual=False, manual_veiculo=None):
    """
    cod_destinos: list of codes entered by the user, e.g. [1080, 1046]
    use_all_codes: if True, process all demand rows and map COD DESTINO from FLUXO
    sheet_name: optional sheet name to read from demand files (Geral, Sábado, Domingo)
    Returns a DataFrame with all matched rows, saving full COD DESTINO values.
    """
    fluxos = os.path.join(caminho_bd, "FLUXO.xlsx")
    db_fluxos = pd.read_excel(fluxos, sheet_name='FLUXOS')
    
    # DEBUG: Track specific PN
    DEBUG_PN = ''
    
    # Load PN_Conta_trabalho for CT filtering during template creation
    pn_ct_lookup = set()  # Will store (FORNECEDOR/COD_IMS, DESENHO) pairs
    try:
        pn_ct_path = os.path.join(caminho_bd, "PN_Conta_trabalho.xlsx")
        if os.path.exists(pn_ct_path):
            db_pn_ct = pd.read_excel(pn_ct_path)
            # Find columns
            col_map = {}
            for col in db_pn_ct.columns:
                col_upper = str(col).upper().strip()
                if 'FORNECEDOR' in col_upper:
                    col_map['FORNECEDOR'] = col
                elif 'DESENHO' in col_upper:
                    col_map['DESENHO'] = col
                elif 'DESTINO' in col_upper:
                    col_map['DESTINO'] = col
            
            if all(k in col_map for k in ['FORNECEDOR', 'DESENHO']):
                for _, row in db_pn_ct.iterrows():
                    try:
                        forn = str(int(float(row[col_map['FORNECEDOR']]))) if pd.notna(row[col_map['FORNECEDOR']]) else ''
                    except (ValueError, TypeError):
                        forn = str(row[col_map['FORNECEDOR']]).strip()
                    
                    try:
                        desenho = str(int(float(row[col_map['DESENHO']]))) if pd.notna(row[col_map['DESENHO']]) else ''
                    except (ValueError, TypeError):
                        desenho = str(row[col_map['DESENHO']]).strip()
                    
                    if forn and desenho:
                        pn_ct_lookup.add((forn, desenho))  # (FORNECEDOR/COD_IMS, DESENHO)

    except Exception as e:
        print(f"[WARNING] Could not load PN_Conta_trabalho: {e}")
    
    # Helper function to check if a PN should be included based on MOT and CT lookup
    def should_include_pn(desenho, destino, mot, cod_ims):
        """
        Returns True if this PN should be included in the template for the given MOT.
        - If MOT=CT: include only if (cod_ims, desenho) IS in pn_ct_lookup
        - If MOT=FTL/LTL: include only if (cod_ims, desenho) NOT in pn_ct_lookup
        - If no COD IMS or no valid MOT: include by default (skip CT filtering)
        - Handles compound COD IMS like "24149/36190" by checking each part
        """
        if len(pn_ct_lookup) == 0:
            return True  # No CT data, include everything
        
        # Normalize MOT
        mot_upper = str(mot).strip().upper() if pd.notna(mot) else ''
        
        # Skip CT filtering if MOT is not CT or FTL/LTL
        if mot_upper not in ['CT', 'FTL', 'LTL']:
            return True  # Include by default
        
        # Normalize COD IMS for lookup
        try:
            cod_ims_str = str(int(float(cod_ims))) if pd.notna(cod_ims) else ''
        except (ValueError, TypeError):
            cod_ims_str = str(cod_ims).strip() if cod_ims else ''
        
        # Skip CT filtering if no COD IMS
        if not cod_ims_str:
            return True  # Include by default
        
        try:
            des_str = str(int(float(desenho))) if pd.notna(desenho) else ''
        except (ValueError, TypeError):
            des_str = str(desenho).strip()
        
        # Handle compound COD IMS (e.g., "24149/36190")
        # Check if ANY part of the compound IMS matches in the CT lookup
        cod_ims_parts = [p.strip() for p in cod_ims_str.split('/')]
        
        is_in_ct = False
        for ims_part in cod_ims_parts:
            key = (ims_part, des_str)  # (COD_IMS_PART, DESENHO)
            if key in pn_ct_lookup:
                is_in_ct = True
                break
        
        if mot_upper == 'CT':
            return is_in_ct  # CT: include only if in CT lookup
        else:  # FTL or LTL
            return not is_in_ct  # FTL/LTL: include only if NOT in CT lookup
    
    all_rows = []  # collect all rows here

    if use_all_codes:
        # Process all demand rows without filtering by COD DESTINO
        df = Processar_Demandas(None, sheet_name=sheet_name)
        
        
        for _, row in df.iterrows():
            cod_forn = str(row["COD FORNECEDOR"]).strip() if pd.notna(row.get("COD FORNECEDOR")) else None
            cod_ims_from_file = str(row.get("COD IMS", "")).strip() if pd.notna(row.get("COD IMS")) else None
            is_flechinha = int(row.get("IS_FLECHINHA", 0))
           
            # DEBUG: Track specific PN
            if row["DESENHO"] == DEBUG_PN:
                print(f"\n[DEBUG] Processing PN {DEBUG_PN}:")
                print(f"  COD FORNECEDOR: {cod_forn}")
                print(f"  COD IMS from file: {cod_ims_from_file}")
                print(f"  QTDE: {row['QTDE']}")
                print(f"  IS_FLECHINHA: {is_flechinha}")

            matched_cod_forn = cod_forn  # usar o original se não encontrar match
            matched_any = False

            # For each fluxo row, if it matches, append a separate output row
            for _, linha_fluxo in db_fluxos.iterrows():
                fornecedor_str = str(linha_fluxo["COD FORNECEDOR"]).strip()
                cods_dest_raw = str(linha_fluxo["COD DESTINO"]).strip()

                # Pega o COD IMS do fluxo (pode estar na coluna COD IMS)
                fluxo_cod_ims = str(linha_fluxo.get("COD IMS", "")).strip() if pd.notna(linha_fluxo.get("COD IMS")) else None
                fluxo_has_ims = fluxo_cod_ims and fluxo_cod_ims != '' and fluxo_cod_ims != '0'
                
                # Match por COD FORNECEDOR ou por COD IMS
                match_fornecedor = cod_forn and cod_forn in fornecedor_str
                match_ims = cod_ims_from_file and fluxo_cod_ims and cod_ims_from_file in fluxo_cod_ims
                
                # DEBUG: Track matching for specific PN
                if row["DESENHO"] == DEBUG_PN and (match_fornecedor or match_ims):
                    print(f"  [MATCH] Fluxo: Forn={fornecedor_str}, Dest={cods_dest_raw}, IMS={fluxo_cod_ims}")
                    print(f"    match_fornecedor={match_fornecedor}, match_ims={match_ims}")
                
                # For REGULAR demands (FLECHINHA=0): Skip if FLUXO has COD IMS AND destination is 1046
                if is_flechinha == 0 and fluxo_has_ims and cods_dest_raw == '1046':
                    # if row["DESENHO"] == DEBUG_PN:
                    #     print(f"  [SKIP] Skipping FLUXO with IMS={fluxo_cod_ims} and dest=1046 (reserved for flechinha)")
                    continue  # Skip this FLUXO row (reserved for flechinha to 1046)
               
                if match_fornecedor or match_ims:
                    matched_any = True
                    nome_veiculo = linha_fluxo["VEICULO PRINCIPAL"]
                    codigo = get_vehicle_code(nome_veiculo)
                    tipo = linha_fluxo.get("TIPO SATURACAO", None)
                    mot = linha_fluxo.get("MOT", None)
                    fluxo_cod_ims_val = linha_fluxo.get("COD IMS", None)
                    fluxo_id = linha_fluxo.get("COD FLUXO", None)
                    cod_dest_full = cods_dest_raw
                    
                    # Se foi match por IMS e arquivo não trazia fornecedor, usa o fornecedor do fluxo
                    matched_fornecedor_to_use = fornecedor_str if (match_ims and not cod_forn) else matched_cod_forn
                    
                    # Filter: only include if PN belongs to this MOT (CT or FTL)
                    cod_ims_for_check = fluxo_cod_ims_val or cod_ims_from_file
                    should_include = should_include_pn(row["DESENHO"], cod_dest_full, mot, cod_ims_for_check)
                    
                    # DEBUG: Track filtering decision
                    if row["DESENHO"] == DEBUG_PN:
                        print(f"  MOT={mot}, COD_IMS={cod_ims_for_check}, DESTINO={cod_dest_full}")
                        print(f"  should_include_pn returned: {should_include}")
                    
                    if should_include:
                        all_rows.append({
                            "COD FORNECEDOR": matched_fornecedor_to_use,
                            "COD IMS": fluxo_cod_ims_val or cod_ims_from_file,
                            "COD FLUXO": fluxo_id,
                            "COD DESTINO": cod_dest_full,
                            "DESENHO": row["DESENHO"],
                            "QTDE": row["QTDE"],
                            "VEICULO": codigo,
                            "TIPO SATURACAO": tipo,
                            "MOT": mot,
                            "FLECHINHA": is_flechinha
                        })
    
                                   
                        
            # If no fluxo match was found for this demand row, still append a row indicating missing fornecedor
            if not matched_any:
                
                all_rows.append({
                    "COD FORNECEDOR": matched_cod_forn,
                    "COD IMS": cod_ims_from_file,
                    "COD FLUXO": None,
                    "COD DESTINO": None,
                    "DESENHO": row["DESENHO"],
                    "QTDE": row["QTDE"],
                    "VEICULO": None,
                    "TIPO SATURACAO": None,
                    "MOT": None,
                    "FLECHINHA": is_flechinha
                })
    else:
        # ensure cod_destinos is a list of strings
       
        cod_destinos = [str(c).strip() for c in cod_destinos]
        cod_destinos = list(set(cod_destinos))  # remove duplicates
        
        # Pass sheet_name to Processar_Demandas for saturação file processing
        df = Processar_Demandas(cod_destinos[0], sheet_name=sheet_name)

        for cod_dest in cod_destinos:
            
            for _, row in df.iterrows():
                cod_forn = str(row["COD FORNECEDOR"]).strip() if pd.notna(row.get("COD FORNECEDOR")) else None
                cod_ims_from_file = str(row.get("COD IMS", "")).strip() if pd.notna(row.get("COD IMS")) else None
                is_flechinha = int(row.get("IS_FLECHINHA", 0))
                
                # Check if this is Flechinho data (COD FORNECEDOR = COD IMS)
                is_flechinho = cod_forn and cod_ims_from_file and cod_forn == cod_ims_from_file
                
                codigo = None
                tipo = None
                mot = None
                cod_ims = None
                cod_dest_full = cod_dest  # default
                matched_cod_forn = cod_forn  # usar o original se não encontrar match
                matched = False  # flag to track if a match was found

                for _, linha_fluxo in db_fluxos.iterrows():
                    fornecedor_str = str(linha_fluxo["COD FORNECEDOR"]).strip()
                    cods_dest_raw = str(linha_fluxo["COD DESTINO"]).strip()
                    
                    # Pega o COD IMS do fluxo (pode estar na coluna COD IMS)
                    fluxo_cod_ims = str(linha_fluxo.get("COD IMS", "")).strip() if pd.notna(linha_fluxo.get("COD IMS")) else None
                    fluxo_has_ims = fluxo_cod_ims and fluxo_cod_ims != '' and fluxo_cod_ims != '0'

                    # For REGULAR demands (FLECHINHA=0): Skip if FLUXO has COD IMS AND destination is 1046
                    if is_flechinha == 0 and fluxo_has_ims and cods_dest_raw == '1046':
                        continue  # Skip this FLUXO row (reserved for flechinha to 1046)

                    # Match logic: EXACT for Flechinho, CONTAINS for others
                    if is_flechinho:
                        # Flechinho: Use EXACT match to avoid matching "1094/1097" when we want "1097"
                        match_fornecedor = cod_forn and cod_forn == fornecedor_str
                    else:
                        # Non-Flechinho: Use CONTAINS match (original logic)
                        match_fornecedor = cod_forn and cod_forn in fornecedor_str
                    
                    match_ims = cod_ims_from_file and fluxo_cod_ims and cod_ims_from_file == fluxo_cod_ims
                    
                    # Exact match for COD DESTINO (no splitting, match the whole string)
                    match_cod_dest = str(cod_dest) == cods_dest_raw
                    
                   
                    
                    if (match_fornecedor or match_ims) and match_cod_dest:
                        nome_veiculo = linha_fluxo["VEICULO PRINCIPAL"]
                        codigo = get_vehicle_code(nome_veiculo)
                        tipo = linha_fluxo.get("TIPO SATURACAO", None)
                        mot = linha_fluxo.get("MOT", None)
                        cod_ims = linha_fluxo.get("COD IMS", None)
                        fluxo_id = linha_fluxo.get("COD FLUXO", None)
                        cod_dest_full = cods_dest_raw
                        # print(f"match_fornecedor={fornecedor_str}, cod_dest={cod_dest}, cods_dest_raw={cods_dest_raw}, match_cod_dest={match_cod_dest}")
                        
                        # Se foi match por IMS, pega o COD FORNECEDOR do fluxo
                        if match_ims and not cod_forn:
                            matched_cod_forn = fornecedor_str
                        
                        matched = True  # set flag to True on match
                        break

                # Only append if matched and PN belongs to this MOT
                cod_ims_for_check = cod_ims or cod_ims_from_file
                if matched and should_include_pn(row["DESENHO"], cod_dest_full, mot, cod_ims_for_check):
                    all_rows.append({
                        "COD FORNECEDOR": matched_cod_forn,
                        "COD IMS": cod_ims or cod_ims_from_file,
                        "COD FLUXO": fluxo_id,
                        "COD DESTINO": cod_dest_full,
                        "DESENHO": row["DESENHO"],
                        "QTDE": row["QTDE"],
                        "VEICULO": codigo,
                        "TIPO SATURACAO": tipo,
                        "MOT": mot,
                        "FLECHINHA": is_flechinha
                    })

   
    df_final = pd.DataFrame(all_rows).drop_duplicates().reset_index(drop=True)

    # For FLECHINHA rows: if the same DESENHO+QTDE has both a COD DESTINO=1046 row
    # AND a non-1046 row (e.g. 1080), keep only the 1046 row.
    if 'FLECHINHA' in df_final.columns and 'COD DESTINO' in df_final.columns:
        flech = df_final[df_final['FLECHINHA'] == 1].copy()
        non_flech = df_final[df_final['FLECHINHA'] != 1]
        if not flech.empty:
            has_1046 = set(
                flech[flech['COD DESTINO'] == '1046']
                .apply(lambda r: (r['DESENHO'], r['QTDE']), axis=1)
            )
            # drop non-1046 flechinha rows whose DESENHO+QTDE also has a 1046 row
            flech = flech[
                ~(
                    (flech['COD DESTINO'] != '1046') &
                    flech.apply(lambda r: (r['DESENHO'], r['QTDE']) in has_1046, axis=1)
                )
            ]
        df_final = pd.concat([non_flech, flech], ignore_index=True)

    # Normalise COD FORNECEDOR to clean strings (no "800006330.0") before writing to Excel.
    # Empty/None stays None so Excel writes an empty cell (not '0', which would cause
    # false substring matches on reload).
    if 'COD FORNECEDOR' in df_final.columns:
        def _norm_forn(val):
            s = str(val).strip()
            if s in ('nan', '', 'None'):
                return None
            if '/' in s:
                return s
            try:
                return str(int(float(s)))
            except (ValueError, TypeError):
                return s
        df_final['COD FORNECEDOR'] = df_final['COD FORNECEDOR'].apply(_norm_forn)

    # If user chose to force a manual vehicle, override the VEICULO column
    if use_manual and manual_veiculo is not None:
        try:
            df_final['VEICULO'] = int(manual_veiculo)
        except Exception:
            df_final['VEICULO'] = manual_veiculo

    # Filter out rows where COD FLUXO is NaN and convert to int
    if 'COD FLUXO' in df_final.columns:
        # Keep only rows where COD FLUXO is not NaN
        df_final = df_final[df_final['COD FLUXO'].notna()].copy()
        # Convert COD FLUXO to int
        if not df_final.empty:
            df_final['COD FLUXO'] = df_final['COD FLUXO'].astype(int)

    df_final.to_excel("Template.xlsx", index=False)
    return df_final  # optionally return for further processing




def apply_filters(event=None):
    """
    Filters the Treeview using "contains" logic for typed text.
    Also handles dropdown selections.
    """
    if event and event.widget.get() == "-- All --":
        event.widget.set('')

    tree.delete(*tree.get_children())

    filters = {col: widget.get() for col, widget in filter_widgets.items()}
    
    column_ids = tree["columns"]

    for row_values in original_tree_data:
        match = True
        row_dict = dict(zip(column_ids, row_values))

        for col_id, filter_value in filters.items():
            if filter_value:
                cell_value = str(row_dict.get(col_id, "")).lower()
                text_to_find = filter_value.lower()
                if text_to_find not in cell_value:
                    match = False
                    break
        
        if match:
            tree.insert("", END, values=row_values)


# Use veiculos_display for UI labels (no duplicate uppercase keys)
veiculos_dict = veiculos_display.copy()


# --------------------- GUI (mantive seu design e cores originais) ---------------------
janela = Tk()
try:
    img = Image.open(resource_path("carreta.png")).resize((140, 100))
    caminhao_img = ImageTk.PhotoImage(img)
except Exception as e:
    print(f"Erro ao carregar imagem da carreta: {e}")
    caminhao_img = None
janela.title("VIAJANTE")
janela.geometry("1400x700")
janela.state('zoomed')
janela.config(bg="#002855")

frame_principal = Frame(janela, bg="#002855")
frame_principal.pack(fill=BOTH, expand=True, pady=(0, 0))

frame_top = Frame(frame_principal, bg="#002855")
frame_top.pack(fill=X, padx=10, pady=5)

# Configure grid columns for proper spacing.
# Row 0 lays out three panels side by side: vehicle selection (far left),
# truck icons (middle), summary/infos (far right). Rows 1-2 hold the
# secondary controls (checkboxes, flechinha, tipo de saturação, cód. destino)
# spanning the full width below that.
frame_top.grid_columnconfigure(0, weight=1, minsize=80)
frame_top.grid_columnconfigure(1, weight=1, minsize=80)
frame_top.grid_columnconfigure(2, weight=1, minsize=80)

frame_selecao = Frame(frame_top,bg="#002855")
frame_selecao.grid(row=0, column=0, sticky='nw', padx=1)

Label(frame_selecao, text="Selecione o tipo de veículo:", font=("Arial", 10, "bold"), bg="#002855", fg="#FFCC00").grid(row=0, column=0, columnspan=3, pady=(0, 3), sticky='w')

veiculo_var = StringVar(value='')
frame_veiculos = Frame(frame_selecao, bg="#002855")
frame_veiculos.grid(row=1, column=0, columnspan=1, sticky='e')

style = ttk.Style()
style.theme_use('clam')
style.configure("Modern.TButton", font=("Arial", 11, "bold"), background="#002855",
                foreground="white", padding=(10, 5), borderwidth=0, relief="flat")
style.map("Modern.TButton", background=[('active', '#004080'), ('!disabled', '#002855')])
style.configure("Highlight.TButton", font=("Arial", 9, "bold"), background="#FFCC00",
                foreground="#002855", padding=(12, 6), borderwidth=2, relief="raised")
style.map("Highlight.TButton", background=[('active', '#FFD633'), ('!disabled', '#FFCC00')])
style.configure("Vehicle.Toolbutton", padding=5, font=("Arial", 9), width=17,
                anchor="center", relief="raised", background="#FFCC00")
style.map("Vehicle.Toolbutton", background=[('active', '#FFD633'), ('selected', '#002855')],
          foreground=[('selected', 'white')])

colunas = 3
# build radio buttons from veiculos_dict (which is the display dict)
for i, (nome, cod) in enumerate(sorted(veiculos_dict.items())):
    rb = ttk.Radiobutton(frame_veiculos, text=nome, variable=veiculo_var,
                         value=str(cod), style="Vehicle.Toolbutton")
    rb.grid(row=i // colunas, column=i % colunas, sticky='w', padx=2, pady=1)

# Custom checkbox function to show dark checkmark
def create_custom_checkbox(parent, text, variable, row, col, columnspan=1):
    frame = Frame(parent, bg="#002855")
    frame.grid(row=row, column=col, columnspan=columnspan, sticky='w', pady=(3,2))
    
    # Canvas for custom checkbox
    canvas = Canvas(frame, width=16, height=16, bg="#002855", highlightthickness=0)
    canvas.pack(side=LEFT, padx=(0, 5))
    
    # Draw checkbox background
    canvas.create_rectangle(2, 2, 14, 14, fill="#FFCC00", outline="#FFCC00", tags="box")
    
    # Label for text
    label = Label(frame, text=text, bg="#002855", fg="white", font=("Arial", 9))
    label.pack(side=LEFT)
    
    def toggle():
        variable.set(not variable.get())
        update_display()
    
    def update_display():
        canvas.delete("check")
        if variable.get():
            # Draw checkmark in dark blue
            canvas.create_line(4, 8, 7, 11, fill="#002855", width=2, tags="check")
            canvas.create_line(7, 11, 12, 4, fill="#002855", width=2, tags="check")
    
    canvas.bind("<Button-1>", lambda e: toggle())
    label.bind("<Button-1>", lambda e: toggle())
    
    update_display()
    return frame

# Row 1: placed directly on frame_top's 3-column grid (the same columns row 0
# uses for frame_selecao / frame_caminhoes / frame_resumo), one group per
# column: (1,0) usar veículo escolhido, (1,1) Flechinha, (1,2) Tipo de Saturação.
frame_row1_col0 = Frame(frame_top, bg="#002855")
frame_row1_col0.grid(row=1, column=0, sticky='nw', padx=(10, 0), pady=(5, 2))

modo_manual = BooleanVar(value=False)
check_manual = create_custom_checkbox(frame_row1_col0, "Usar veículo escolhido para todos", modo_manual, 0, 0)

label_veiculo = Label(frame_row1_col0, text="", bg="#002855", fg="#FFCC00", font=("Arial", 9, "bold"))
label_veiculo.grid(row=0, column=1, sticky='w', padx=(10, 0))



frame_row1_col1 = Frame(frame_top, bg="#002855")

frame_row1_col1.grid(row=1, column=1, pady=(5, 2), sticky='nw', padx=(10,100))

# Flechinha dropdown for sheet selection
Label(frame_row1_col1, text="Flechinha:", font=("Arial", 10, "bold"), bg="#002855", fg="#FFCC00").pack(side=LEFT)


flechinha_var = StringVar(value='')

# Configure style for Flechinha combobox with yellow background
style.configure('Flechinha.TCombobox', fieldbackground='#FFCC00', background='#FFCC00', foreground='#002855')
style.map('Flechinha.TCombobox',
          fieldbackground=[('readonly', '#FFCC00')],
          selectbackground=[('readonly', '#FFCC00')],
          selectforeground=[('readonly', '#002855')],
          foreground=[('readonly', '#002855')])

flechinha_combo = ttk.Combobox(frame_row1_col1, textvariable=flechinha_var, width=12, state='readonly',
                                font=("Arial", 9), style='Flechinha.TCombobox')
flechinha_combo['values'] = ['', 'Geral', 'Sábado', 'Domingo', 'Feriado']
flechinha_combo.pack(side=LEFT)

# Tipo de Saturação: switches the main table into the ad-hoc PN calculator.
# Selecting any of the three options (including the blank one) activates the
# ad-hoc panel; the value chosen is just a tag carried on the calculation/export.
frame_row1_col2 = Frame(frame_top, bg="#002855")
frame_row1_col2.grid(row=1, column=2, sticky='ne', padx=(0, 100), pady=(5, 2))

Label(frame_row1_col2, text="Tipo de Saturação:", font=("Arial", 10, "bold"), bg="#002855", fg="#FFCC00").pack(side=LEFT, padx=(0, 5))
tipo_saturacao_var = StringVar(value='')

tipo_saturacao_combo = ttk.Combobox(frame_row1_col2, textvariable=tipo_saturacao_var, width=10, state='readonly',
                                     font=("Arial", 9), style='Flechinha.TCombobox')
tipo_saturacao_combo['values'] = ['', 'Volume', 'Peso']
tipo_saturacao_combo.pack(side=LEFT)

# Row 2: same pattern — (2,0) usar todos os cód destino, (2,1) Cód. Destino
# entry, (2,2) Atualizar Dados button.
frame_row2_col0 = Frame(frame_top, bg="#002855")
frame_row2_col0.grid(row=2, column=0, sticky='nw', padx=(10, 0), pady=(0, 5))

use_all_cod_destino = BooleanVar(value=False)
check_all_cod = create_custom_checkbox(frame_row2_col0, "Usar todos os COD DESTINO dos arquivos", use_all_cod_destino, 0, 0)

frame_row2_col1 = Frame(frame_top, bg="#002855")
frame_row2_col1.grid(row=2, column=1, sticky='nw',pady=(0, 5))

Label(frame_row2_col1, text="Cód. Destino:", font=("Arial", 10, "bold"), bg="#002855", fg="#FFCC00").pack(side=LEFT)
cod_destino_var = StringVar(value='1080')

def validate_numeric(P):
    # Allow digits, commas, and optional spaces
    return all(c.isdigit() or c in [',', ' ','/',''] for c in P)


vcmd = (janela.register(validate_numeric), '%P')
entry_cod_destino = Entry(frame_row2_col1, textvariable=cod_destino_var, width=12, validate="key", validatecommand=vcmd)
entry_cod_destino.pack(side=LEFT, padx=5)

frame_row2_col2 = Frame(frame_top, bg="#002855")
frame_row2_col2.grid(row=2, column=2, sticky='ne', padx=(0, 100), pady=(0, 5))


Label(frame_row2_col2, text="Realizar Calculo", font=("Arial", 10, "bold"), bg="#002855", fg="#FFCC00").pack(side=LEFT)
btn_atualizar = ttk.Button(frame_row2_col2, text="Calcular",
                           command=lambda: atualizar(), style="Highlight.TButton")
btn_atualizar.pack(side=LEFT)


def _on_tipo_saturacao_change(event=None):
    ativar_modo_manual()


tipo_saturacao_combo.bind('<<ComboboxSelected>>', _on_tipo_saturacao_change)

# Configure the dropdown list colors
janela.option_add('*TCombobox*Listbox.background', '#FFCC00')
janela.option_add('*TCombobox*Listbox.foreground', '#002855')
janela.option_add('*TCombobox*Listbox.selectBackground', '#FFD633')
janela.option_add('*TCombobox*Listbox.selectForeground', '#002855')

frame_caminhoes = Frame(frame_top,  bg="#002855")
frame_caminhoes.grid(row=0, column=1)

canvas_caminhoes = Canvas(frame_caminhoes, width=490, height=250, bg="#002855", highlightthickness=0)

canvas_caminhoes.pack()

frame_resumo = Frame(frame_top, bg="#002855")
frame_resumo.grid(row=0, column=2, sticky='ne', padx=(0, 10))

tree_resumo = ttk.Treeview(frame_resumo, columns=("Info", "Valor"), show="headings", height=6)
tree_resumo.heading("Info", text="Info")
tree_resumo.heading("Valor", text="Valor")
tree_resumo.column("Info", width=140, anchor='center')
tree_resumo.column("Valor", width=120, anchor='center')

# Configure row height and font size for summary table
style.configure("Treeview", rowheight=25, font=("Arial", 10))

tree_resumo.pack()
for item in ["Ocupação Total", "Qtd Veículos", "Volume Total", "Peso Total", "Embalagens"]:
    tree_resumo.insert("", END, values=(item, ""))

frame_bottom = Frame(frame_principal, bg="white")
frame_bottom.pack(fill=BOTH, expand=True, padx=10, pady=(0, 0))

# Loading label - position in data area
loading_label = Label(frame_bottom, text="Processando... Por favor, aguarde.",
                      font=("Arial", 14, "bold"), bg="#002855", fg="#FFCC00",
                      relief="solid", borderwidth=2, padx=15, pady=8)

frame_filters = Frame(frame_bottom,  bg="#002855")
frame_filters.pack(fill=X, pady=(5, 2))

# Create a frame for the treeview with scrollbars
tree_frame = Frame(frame_bottom, bg="white")
tree_frame.pack(fill=BOTH, expand=True)

scroll_y = Scrollbar(tree_frame, orient=VERTICAL)
scroll_y.pack(side=RIGHT, fill=Y)

scroll_x = Scrollbar(tree_frame, orient=HORIZONTAL)
scroll_x.pack(side=BOTTOM, fill=X)

tree = ttk.Treeview(tree_frame, yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
tree.pack(fill=BOTH, expand=True)

scroll_y.config(command=tree.yview)
scroll_x.config(command=tree.xview)

style.configure("Treeview.Heading", background="#002855", foreground="#FFCC00",
                font=("Arial", 8, "bold"), relief="flat")
style.map("Treeview.Heading", background=[('active', '#004080')])


# ======================= Ad-hoc PN saturation calculator =======================
# Manual input panel: hidden by default, shown when a "Tipo de Saturação"
# option is clicked. Lets the user type/paste Fornecedor-IMS + PN + Quantidade
# rows and compute QME/M³/Peso/SAT using the exact same pipeline as the batch
# flow (DB.calcular_saturacao_manual), so the numbers never diverge.
frame_manual_input = Frame(frame_bottom, bg="white")

frame_manual_header = Frame(frame_manual_input, bg="white")
frame_manual_header.pack(fill=X, pady=(5, 2))

Label(frame_manual_header, text="Calculadora de Saturação por PN", font=("Arial", 10, "bold"),
      bg="white", fg="#002855").pack(side=LEFT, padx=(5, 15))

manual_status_label = Label(frame_manual_header, text="", font=("Arial", 9), bg="white", fg="#002855")
manual_status_label.pack(side=LEFT, padx=5)

btn_manual_exportar = ttk.Button(frame_manual_header, text="Exportar", style="Modern.TButton",
                                  command=lambda: exportar_manual())
btn_manual_exportar.pack(side=RIGHT, padx=5)

btn_manual_limpar = ttk.Button(frame_manual_header, text="Limpar", style="Modern.TButton",
                                command=lambda: limpar_manual())
btn_manual_limpar.pack(side=RIGHT, padx=5)

# No dedicated "Calcular" button here anymore — the top "Calcular" button
# (btn_atualizar) drives this flow too, based on Tipo de Saturação. See atualizar().

# --- Scrollable input grid (Fornecedor/IMS, PN, Quantidade) ---
# Input grid and results share a resizable vertical split (drag the sash to
# see more of either) instead of a fixed-height input grid, which used to
# eat a fixed 260px and leave little/no room for the results table on
# smaller screens.
manual_paned = ttk.PanedWindow(frame_manual_input, orient=VERTICAL)
manual_paned.pack(fill=BOTH, expand=True, padx=5, pady=(0, 5))

frame_manual_grid_outer = Frame(manual_paned, bg="white", height=200)
frame_manual_grid_outer.pack_propagate(False)

style.configure("Small.TButton", font=("Arial", 8), padding=(6, 2))

# Toolbar: row-selection tools (Excel-like "select rows, then clear/delete").
frame_manual_toolbar = Frame(frame_manual_grid_outer, bg="white")
frame_manual_toolbar.pack(side=TOP, fill=X, pady=(0, 2))

manual_selection_label = Label(frame_manual_toolbar, text="", font=("Arial", 8), bg="white", fg="#002855")
manual_selection_label.pack(side=RIGHT, padx=(10, 5))

manual_grid_canvas = Canvas(frame_manual_grid_outer, bg="white", highlightthickness=0)
manual_grid_scroll = Scrollbar(frame_manual_grid_outer, orient=VERTICAL, command=manual_grid_canvas.yview)
manual_grid_canvas.configure(yscrollcommand=manual_grid_scroll.set)
manual_grid_scroll.pack(side=RIGHT, fill=Y)
manual_grid_canvas.pack(side=LEFT, fill=BOTH, expand=True)

manual_grid_inner = Frame(manual_grid_canvas, bg="white")
manual_grid_canvas_window = manual_grid_canvas.create_window((0, 0), window=manual_grid_inner, anchor='nw')


def _on_manual_grid_configure(event=None):
    manual_grid_canvas.configure(scrollregion=manual_grid_canvas.bbox("all"))


manual_grid_inner.bind("<Configure>", _on_manual_grid_configure)


def _on_manual_grid_canvas_resize(event):
    manual_grid_canvas.itemconfig(manual_grid_canvas_window, width=event.width)


manual_grid_canvas.bind("<Configure>", _on_manual_grid_canvas_resize)


def _on_manual_mousewheel(event):
    # Lets the wheel scroll the grid no matter which cell/row-number/blank
    # area the cursor is over, not just when hovering the scrollbar.
    direction = -1 if event.delta > 0 else 1
    manual_grid_canvas.yview_scroll(direction, "units")
    return "break"


def _bind_manual_mousewheel(widget):
    widget.bind("<MouseWheel>", _on_manual_mousewheel)


manual_grid_canvas.bind("<MouseWheel>", _on_manual_mousewheel)
manual_grid_inner.bind("<MouseWheel>", _on_manual_mousewheel)

# Column 0 is a row-number "gutter" used purely for row selection (click,
# Ctrl+click, Shift+click), like clicking row numbers in Excel. Columns 1-3
# headers select the whole column below them (click, or drag across headers
# to span several columns), same idea applied to columns instead of rows.
Label(manual_grid_inner, text="#", font=("Arial", 9, "bold"), bg="#FFCC00", fg="#002855",
      width=3, relief="ridge").grid(row=0, column=0, sticky='ew')
header_ims = Label(manual_grid_inner, text="Fornecedor / IMS", font=("Arial", 9, "bold"), bg="#FFCC00", fg="#002855",
                    width=18, relief="ridge", cursor="hand2")
header_ims.grid(row=0, column=1, sticky='ew')
header_pn = Label(manual_grid_inner, text="PN (Desenho)", font=("Arial", 9, "bold"), bg="#FFCC00", fg="#002855",
                   width=18, relief="ridge", cursor="hand2")
header_pn.grid(row=0, column=2, sticky='ew')
header_qtde = Label(manual_grid_inner, text="Quantidade", font=("Arial", 9, "bold"), bg="#FFCC00", fg="#002855",
                     width=14, relief="ridge", cursor="hand2")
header_qtde.grid(row=0, column=3, sticky='ew')

manual_grid_inner.grid_columnconfigure(0, weight=0)
manual_grid_inner.grid_columnconfigure(1, weight=1)
manual_grid_inner.grid_columnconfigure(2, weight=1)
manual_grid_inner.grid_columnconfigure(3, weight=1)

manual_rows = []  # list of dicts: {'selector': Label, 'ims': Entry, 'pn': Entry, 'qtde': Entry}
MANUAL_COL_KEYS = ['ims', 'pn', 'qtde']
manual_headers = [header_ims, header_pn, header_qtde]
manual_selected_rows = set()
manual_last_clicked_row = [None]

# Cell/column range selection (separate from row selection above): click+drag
# over entry cells selects a rectangular range; click/drag over a column
# header selects whole columns. Delete then clears whatever is selected here.
manual_selected_cells = set()  # set of (row_idx, col_idx), col_idx indexes MANUAL_COL_KEYS
manual_cell_anchor = [None]
manual_widget_cell = {}  # id(entry) -> (row_idx, col_idx)
manual_header_col = {id(h): i for i, h in enumerate(manual_headers)}

for _col_idx, _header in enumerate(manual_headers):
    _header.bind('<Button-1>', lambda e, ci=_col_idx: _on_header_press(e, ci))
    _header.bind('<B1-Motion>', lambda e, ci=_col_idx: _on_header_motion(e, ci))


def _scroll_to_row(row_idx):
    # Keeps the target row visible when navigating with arrow keys, since
    # the grid can hold many more rows than fit in the visible canvas area.
    if row_idx < 0 or row_idx >= len(manual_rows):
        return
    manual_grid_inner.update_idletasks()
    bbox = manual_grid_canvas.bbox("all")
    if not bbox:
        return
    total_height = bbox[3] - bbox[1]
    if total_height <= 0:
        return
    widget = manual_rows[row_idx]['pn']
    y = widget.winfo_y()
    h = widget.winfo_height()
    canvas_height = manual_grid_canvas.winfo_height()
    top_frac, bottom_frac = manual_grid_canvas.yview()
    view_top = top_frac * total_height
    view_bottom = bottom_frac * total_height
    if y < view_top:
        manual_grid_canvas.yview_moveto(y / total_height)
    elif y + h > view_bottom:
        manual_grid_canvas.yview_moveto(max(0, (y + h - canvas_height)) / total_height)


def _update_manual_grid_highlight():
    for idx, row in enumerate(manual_rows):
        row_selected = idx in manual_selected_rows
        row['selector'].config(bg="#FFCC00" if row_selected else "#e8e8e8",
                                fg="#002855" if row_selected else "#333333")
        for col_idx, key in enumerate(MANUAL_COL_KEYS):
            if row_selected:
                entry_bg = "#FFF3CD"
            elif (idx, col_idx) in manual_selected_cells:
                entry_bg = "#D6EAF8"
            else:
                entry_bg = "white"
            row[key].config(bg=entry_bg)
    n = len(manual_selected_rows)
    manual_selection_label.config(text=f"{n} linha(s) selecionada(s)" if n else "")


def _on_row_selector_click(event, row_idx):
    # Click = select only this row; Ctrl+click = toggle; Shift+click = range,
    # matching the usual Excel row-number gutter behavior.
    manual_selected_cells.clear()
    manual_cell_anchor[0] = None
    shift = bool(event.state & 0x0001)
    ctrl = bool(event.state & 0x0004)
    if shift and manual_last_clicked_row[0] is not None:
        lo, hi = sorted((manual_last_clicked_row[0], row_idx))
        if not ctrl:
            manual_selected_rows.clear()
        manual_selected_rows.update(range(lo, hi + 1))
    elif ctrl:
        if row_idx in manual_selected_rows:
            manual_selected_rows.discard(row_idx)
        else:
            manual_selected_rows.add(row_idx)
        manual_last_clicked_row[0] = row_idx
    else:
        manual_selected_rows.clear()
        manual_selected_rows.add(row_idx)
        manual_last_clicked_row[0] = row_idx
    _update_manual_grid_highlight()


def clear_manual_selection():
    manual_selected_rows.clear()
    manual_last_clicked_row[0] = None
    manual_selected_cells.clear()
    manual_cell_anchor[0] = None
    _update_manual_grid_highlight()


def _set_cell_selection_range(anchor, current):
    manual_selected_cells.clear()
    row_lo, row_hi = sorted((anchor[0], current[0]))
    col_lo, col_hi = sorted((anchor[1], current[1]))
    for r in range(row_lo, row_hi + 1):
        for c in range(col_lo, col_hi + 1):
            manual_selected_cells.add((r, c))


def _on_cell_button_press(event, row_idx, col_idx):
    # Plain click just places the text cursor (selection stays empty until a
    # drag actually leaves this cell) — Delete should still behave normally
    # for a simple click-then-type.
    manual_selected_rows.clear()
    manual_selected_cells.clear()
    manual_cell_anchor[0] = (row_idx, col_idx)
    _update_manual_grid_highlight()


def _on_cell_button_motion(event, row_idx, col_idx):
    anchor = manual_cell_anchor[0]
    if anchor is None:
        return
    widget = event.widget.winfo_containing(event.x_root, event.y_root)
    cell = manual_widget_cell.get(id(widget)) if widget is not None else None
    if cell is None:
        return
    if cell == anchor and not manual_selected_cells:
        return  # still hovering the starting cell — no drag yet
    _set_cell_selection_range(anchor, cell)
    _update_manual_grid_highlight()


def _on_header_press(event, col_idx):
    manual_selected_rows.clear()
    manual_cell_anchor[0] = (0, col_idx)
    if manual_rows:
        _set_cell_selection_range((0, col_idx), (len(manual_rows) - 1, col_idx))
        manual_rows[0][MANUAL_COL_KEYS[col_idx]].focus_set()
    _update_manual_grid_highlight()


def _on_header_motion(event, col_idx):
    anchor = manual_cell_anchor[0]
    if anchor is None or not manual_rows:
        return
    widget = event.widget.winfo_containing(event.x_root, event.y_root)
    target_col = manual_header_col.get(id(widget)) if widget is not None else None
    if target_col is None:
        return
    _set_cell_selection_range((0, anchor[1]), (len(manual_rows) - 1, target_col))
    _update_manual_grid_highlight()


def _clear_selected_cells(event=None):
    # Bound to <Delete> on every grid Entry; only takes over when there is an
    # active drag/column selection, otherwise falls through to the default
    # single-character delete.
    if not manual_selected_cells:
        return None
    for (r, c) in manual_selected_cells:
        if r < len(manual_rows):
            manual_rows[r][MANUAL_COL_KEYS[c]].delete(0, END)
    return "break"


def clear_selected_rows():
    """Empties the selected rows' cells but keeps the rows in place."""
    if not manual_selected_rows:
        messagebox.showinfo("Nenhuma linha selecionada",
                             "Selecione ao menos uma linha (clique no número da linha) para limpar.")
        return
    for idx in manual_selected_rows:
        for key in MANUAL_COL_KEYS:
            manual_rows[idx][key].delete(0, END)
    _on_manual_grid_configure()


def _get_manual_row_values(row_entries):
    return {key: row_entries[key].get() for key in MANUAL_COL_KEYS}


def _rebuild_manual_grid(values_list):
    for row in manual_rows:
        row['selector'].destroy()
        for key in MANUAL_COL_KEYS:
            manual_widget_cell.pop(id(row[key]), None)
            row[key].destroy()
    manual_rows.clear()
    manual_selected_cells.clear()
    manual_cell_anchor[0] = None

    total_rows = max(20, len(values_list))
    for i in range(total_rows):
        row_entries = add_manual_row()
        if i < len(values_list):
            for key in MANUAL_COL_KEYS:
                row_entries[key].insert(0, values_list[i].get(key, ''))

    _update_manual_grid_highlight()
    _on_manual_grid_configure()


def delete_selected_rows():
    """Removes the selected rows entirely, shifting the remaining rows up."""
    if not manual_selected_rows:
        messagebox.showinfo("Nenhuma linha selecionada",
                             "Selecione ao menos uma linha (clique no número da linha) para excluir.")
        return
    remaining_values = [
        _get_manual_row_values(row) for idx, row in enumerate(manual_rows)
        if idx not in manual_selected_rows
    ]
    clear_manual_selection()
    _rebuild_manual_grid(remaining_values)


def _handle_manual_paste(event, row_idx, col_idx):
    try:
        clip = janela.clipboard_get()
    except Exception:
        return "break"
    clip = clip.replace('\r\n', '\n').replace('\r', '\n')
    pasted_lines = clip.split('\n')
    if pasted_lines and pasted_lines[-1] == '':
        pasted_lines.pop()
    for i, line_text in enumerate(pasted_lines):
        cells = line_text.split('\t')
        target_row = row_idx + i
        while target_row >= len(manual_rows):
            add_manual_row()
        for j, val in enumerate(cells):
            col = col_idx + j
            if col > 2:
                break
            entry = manual_rows[target_row][MANUAL_COL_KEYS[col]]
            entry.delete(0, END)
            entry.insert(0, val.strip())
    _on_manual_grid_configure()
    return "break"


def _handle_manual_enter(event, row_idx, col_idx):
    # Excel-like behavior: Enter moves down to the same column on the next row.
    target_row = row_idx + 1
    while target_row >= len(manual_rows):
        add_manual_row()
    next_entry = manual_rows[target_row][MANUAL_COL_KEYS[col_idx]]
    next_entry.focus_set()
    next_entry.icursor(END)
    _scroll_to_row(target_row)
    return "break"


def _handle_manual_arrow(event, row_idx, col_idx, direction):
    # Excel-like arrow-key navigation between cells. Up/Down always move a
    # row (a single-line Entry has no meaningful "up/down" within its text).
    # Left/Right only jump to the neighboring cell when the cursor is
    # already at the start/end of the text, so normal in-text cursor
    # movement (and text selection) still works.
    entry = manual_rows[row_idx][MANUAL_COL_KEYS[col_idx]]

    if direction == 'up':
        if row_idx == 0:
            return "break"
        target_row, target_col = row_idx - 1, col_idx
    elif direction == 'down':
        target_row = row_idx + 1
        while target_row >= len(manual_rows):
            add_manual_row()
        target_col = col_idx
    elif direction == 'left':
        if entry.index(INSERT) != 0:
            return None
        if col_idx > 0:
            target_row, target_col = row_idx, col_idx - 1
        elif row_idx > 0:
            target_row, target_col = row_idx - 1, len(MANUAL_COL_KEYS) - 1
        else:
            return "break"
    elif direction == 'right':
        if entry.index(INSERT) != len(entry.get()):
            return None
        if col_idx < len(MANUAL_COL_KEYS) - 1:
            target_row, target_col = row_idx, col_idx + 1
        else:
            target_row = row_idx + 1
            while target_row >= len(manual_rows):
                add_manual_row()
            target_col = 0
    else:
        return None

    target = manual_rows[target_row][MANUAL_COL_KEYS[target_col]]
    target.focus_set()
    target.icursor(0 if direction == 'right' else END)
    _scroll_to_row(target_row)
    return "break"


def add_manual_row():
    r = len(manual_rows) + 1  # +1 because row 0 is the header
    row_index = len(manual_rows)

    lbl_sel = Label(manual_grid_inner, text=str(row_index + 1), font=("Arial", 8), bg="#e8e8e8",
                     fg="#333333", width=3, relief="raised", cursor="hand2")
    lbl_sel.grid(row=r, column=0, sticky='nsew', padx=1, pady=1)
    lbl_sel.bind('<Button-1>', lambda e, ri=row_index: _on_row_selector_click(e, ri))
    _bind_manual_mousewheel(lbl_sel)

    e_ims = Entry(manual_grid_inner, width=20, font=("Arial", 9))
    e_pn = Entry(manual_grid_inner, width=20, font=("Arial", 9))
    e_qtde = Entry(manual_grid_inner, width=16, font=("Arial", 9))
    e_ims.grid(row=r, column=1, sticky='ew', padx=1, pady=1)
    e_pn.grid(row=r, column=2, sticky='ew', padx=1, pady=1)
    e_qtde.grid(row=r, column=3, sticky='ew', padx=1, pady=1)

    row_entries = {'selector': lbl_sel, 'ims': e_ims, 'pn': e_pn, 'qtde': e_qtde}
    for col_idx, key in enumerate(MANUAL_COL_KEYS):
        entry = row_entries[key]
        entry.bind('<Control-v>', lambda e, ri=row_index, ci=col_idx: _handle_manual_paste(e, ri, ci))
        entry.bind('<Return>', lambda e, ri=row_index, ci=col_idx: _handle_manual_enter(e, ri, ci))
        entry.bind('<Up>', lambda e, ri=row_index, ci=col_idx: _handle_manual_arrow(e, ri, ci, 'up'))
        entry.bind('<Down>', lambda e, ri=row_index, ci=col_idx: _handle_manual_arrow(e, ri, ci, 'down'))
        entry.bind('<Left>', lambda e, ri=row_index, ci=col_idx: _handle_manual_arrow(e, ri, ci, 'left'))
        entry.bind('<Right>', lambda e, ri=row_index, ci=col_idx: _handle_manual_arrow(e, ri, ci, 'right'))
        entry.bind('<Button-1>', lambda e, ri=row_index, ci=col_idx: _on_cell_button_press(e, ri, ci), add='+')
        entry.bind('<B1-Motion>', lambda e, ri=row_index, ci=col_idx: _on_cell_button_motion(e, ri, ci), add='+')
        entry.bind('<Delete>', _clear_selected_cells)
        manual_widget_cell[id(entry)] = (row_index, col_idx)
        _bind_manual_mousewheel(entry)
    manual_rows.append(row_entries)
    return row_entries


for _ in range(20):
    add_manual_row()


def _add_manual_row_and_scroll():
    add_manual_row()
    _on_manual_grid_configure()
    _scroll_to_row(len(manual_rows) - 1)


btn_manual_add_row = ttk.Button(frame_manual_toolbar, text="+ Linha", style="Small.TButton",
                                 command=_add_manual_row_and_scroll)
btn_manual_add_row.pack(side=LEFT, padx=2)

btn_manual_clear_rows = ttk.Button(frame_manual_toolbar, text="Limpar Selecionadas", style="Small.TButton",
                                    command=clear_selected_rows)
btn_manual_clear_rows.pack(side=LEFT, padx=2)

btn_manual_delete_rows = ttk.Button(frame_manual_toolbar, text="Excluir Linhas", style="Small.TButton",
                                     command=delete_selected_rows)
btn_manual_delete_rows.pack(side=LEFT, padx=2)

# --- Results area (per-PN table + totals) ---
frame_manual_results = Frame(manual_paned, bg="white")

manual_paned.add(frame_manual_grid_outer, weight=1)
manual_paned.add(frame_manual_results, weight=3)

manual_scroll_y = Scrollbar(frame_manual_results, orient=VERTICAL)
manual_scroll_y.pack(side=RIGHT, fill=Y)
manual_scroll_x = Scrollbar(frame_manual_results, orient=HORIZONTAL)
manual_scroll_x.pack(side=BOTTOM, fill=X)

tree_manual = ttk.Treeview(frame_manual_results, yscrollcommand=manual_scroll_y.set, xscrollcommand=manual_scroll_x.set)
tree_manual.pack(fill=BOTH, expand=True)
manual_scroll_y.config(command=tree_manual.yview)
manual_scroll_x.config(command=tree_manual.xview)

manual_last_template = None
manual_last_resumo = None


def mostrar_modo_manual():
    frame_filters.pack_forget()
    tree_frame.pack_forget()
    frame_manual_input.pack(fill=BOTH, expand=True)


def mostrar_modo_batch():
    frame_manual_input.pack_forget()
    frame_filters.pack(fill=X, pady=(5, 2))
    tree_frame.pack(fill=BOTH, expand=True)


def ativar_modo_manual():
    if tipo_saturacao_var.get():
        mostrar_modo_manual()
    else:
        mostrar_modo_batch()


def atualizar_tree_resumo(resumo=None):
    """Refreshes the top-right 'Info/Valor' totals table.

    Shared by both pipelines (batch DB.completar_informacoes writes to it
    directly; the ad-hoc PN calculator below has no DB write step, so it
    calls this instead) so the totals panel always reflects whichever
    calculation the user last ran, and clears cleanly when asked to.
    """
    if resumo is None:
        linhas = [
            ("Ocupação Total", ""), ("Qtd Veículos", ""),
            ("Volume Total", ""), ("Peso Total", ""), ("Embalagens", ""),
        ]
    else:
        linhas = [
            ("Ocupação Total", f"{resumo['ocupacao']:.2f}%"),
            ("Qtd Veículos", resumo['qtd_veiculos']),
            ("Volume Total", f"{resumo['volume']:.1f} m³"),
            ("Peso Total", f"{resumo['peso']:.1f} kg"),
            ("Embalagens", int(resumo['embalagens'])),
        ]
    tree_resumo.delete(*tree_resumo.get_children())
    for item in linhas:
        tree_resumo.insert("", END, values=item)


def limpar_manual():
    global manual_last_template, manual_last_resumo
    for row_entries in manual_rows:
        row_entries['ims'].delete(0, END)
        row_entries['pn'].delete(0, END)
        row_entries['qtde'].delete(0, END)
    clear_manual_selection()
    tree_manual.delete(*tree_manual.get_children())
    manual_status_label.config(text="")
    atualizar_tree_resumo(None)
    manual_last_template = None
    manual_last_resumo = None


def calcular_manual():
    """Ad-hoc PN saturation flow. Invoked from atualizar() (the top "Calcular"
    button) when Tipo de Saturação is set, so it shares that button's spinner
    (start_loading/finalizar_status) and runs off the UI thread like the batch
    flow does.
    """
    cod = veiculo_var.get()
    if not cod:
        messagebox.showwarning("Veículo não selecionado", "Selecione um tipo de veículo antes de calcular.")
        return

    itens = []
    for row_entries in manual_rows:
        forn = row_entries['ims'].get().strip()
        pn = row_entries['pn'].get().strip()
        qtde_str = row_entries['qtde'].get().strip()
        if not pn and not qtde_str:
            continue
        try:
            qtde = float(qtde_str.replace(',', '.'))
        except ValueError:
            qtde = 0
        itens.append({'FORNECEDOR_IMS': forn, 'DESENHO': pn, 'QTDE': qtde})

    if not itens:
        messagebox.showinfo("Nada para calcular", "Informe ao menos uma linha com PN e Quantidade.")
        return

    start_loading()

    def processar():
        global manual_last_template, manual_last_resumo
        try:
            template, resumo = calcular_saturacao_manual(itens, int(cod), tipo_saturacao_var.get().upper())
        except Exception as e:
            error_msg = str(e)
            loading_label.spinning = False
            janela.after(0, lambda: finalizar_status(f"Erro: {error_msg}", "red"))
            janela.after(0, lambda: messagebox.showerror("Erro no cálculo", error_msg))
            return

        manual_last_template = template
        manual_last_resumo = resumo

        display_cols = ['COD FORNECEDOR', 'FORNECEDOR', 'DESENHO', 'QTDE', 'DESCRIÇÃO MATERIAL', 'MDR',
                         'DESCRIÇÃO DA EMBALAGEM', 'QME', 'QTD EMBALAGENS', 'M³', 'PESO MAT', 'PESO MDR',
                         'PESO TOTAL', 'SAT VOLUME (%)', 'SAT PESO (%)']
        display_cols = [c for c in display_cols if c in template.columns]

        tree_manual.delete(*tree_manual.get_children())
        tree_manual["columns"] = display_cols
        tree_manual["show"] = "headings"
        for col in display_cols:
            tree_manual.heading(col, text=col)
            tree_manual.column(col, width=110, anchor="center", stretch=False)
        for _, row in template[display_cols].iterrows():
            tree_manual.insert("", END, values=list(row))

        # Ocupação/Veículos/Volume/Peso/Embalagens already show in tree_resumo
        # (top-right panel) via atualizar_tree_resumo below, so no separate
        # status text here.
        atualizar_tree_resumo(resumo)
        desenhar_caminhoes(canvas_caminhoes, resumo['ocupacao'], caminhao_img)

        loading_label.spinning = False
        janela.after(0, lambda: finalizar_status("Concluído com sucesso!", "#2e8b57"))

    threading.Thread(target=processar, daemon=True).start()


def exportar_manual():
    if manual_last_template is None or manual_last_resumo is None:
        messagebox.showinfo("Nada para exportar", "Clique em Calcular antes de exportar.")
        return
    try:
        caminho = exportar_saturacao_manual(
            manual_last_template, manual_last_resumo, tipo_saturacao_var.get().upper(), int(veiculo_var.get())
        )
    except Exception as e:
        messagebox.showerror("Erro ao exportar", str(e))
        return
    show_temporary_message(janela, "Exportado", f"Resultado adicionado em:\n{caminho}", kind="info", timeout=6000)


def atualizar():
    # Tipo de Saturação set: this button drives the ad-hoc PN calculator
    # instead of the normal demand-based batch flow.
    if tipo_saturacao_var.get():
        calcular_manual()
        return

    # Leaving the ad-hoc PN calculator, if it was open, and back to the
    # normal demand-based batch table.
    mostrar_modo_batch()

    # --- Start spinner ---
    start_loading()

    def processar():
        try:
            cod_destino_str = cod_destino_var.get()
            try:
                cod_destino_values = [int(code.strip()) for code in cod_destino_str.split(',') if code.strip().isdigit()]
                if not cod_destino_values:
                    cod_destino_values = [1080]  # fallback if empty
            except ValueError:
                cod_destino_values = [1080]

            # cod = veiculo_var.get()
            # label_veiculo.config(text=f"Código selecionado: {cod}")

            # Prepare manual vehicle code to pass into input_demanda and consolidar_dados
            try:
                manual_code = int(cod) if cod not in [None, ''] else None
            except Exception:
                manual_code = cod if cod not in [None, ''] else None

            if cod:
                # Limpa erros anteriores antes de processar
                limpar_erros()
                
                # split input codes by comma
                cod_destino_values = [c.strip() for c in cod_destino_var.get().split(',') if c.strip()]
                # Use all COD DESTINO if checkbox is checked
                use_all = use_all_cod_destino.get()
                # Get selected sheet name from Flechinha dropdown (only if not empty)
                selected_sheet = flechinha_var.get() if flechinha_var.get() else None
                df_final = input_demanda(cod_destino_values, use_all_codes=use_all, sheet_name=selected_sheet, use_manual=modo_manual.get(), manual_veiculo=manual_code)  # all codes processed together

                completar_informacoes(
                    tree, int(cod), tree_resumo, canvas_caminhoes, caminhao_img, usar_manual=modo_manual.get()
                )

                global original_tree_data
                original_tree_data = [tree.item(child)['values'] for child in tree.get_children()]

                columns_to_filter = ['COD FORNECEDOR', 'FORNECEDOR', 'DESENHO']
                all_table_columns = list(tree["columns"])

                if not filter_widgets:
                    for widget in frame_filters.winfo_children():
                        widget.destroy()

                    for col_id in columns_to_filter:
                        if col_id in all_table_columns:
                            col_frame = Frame(frame_filters)
                            col_frame.pack(side=LEFT, padx=2, fill=X, expand=True)
                            Label(col_frame, text=col_id, font=("Arial", 8)).pack(anchor='w')
                            combo = ttk.Combobox(col_frame, font=("Arial", 9))
                            combo.pack(fill=X)
                            combo.bind('<KeyRelease>', apply_filters)
                            combo.bind('<<ComboboxSelected>>', apply_filters)
                            filter_widgets[col_id] = combo

                for col_id, combo in filter_widgets.items():
                    col_index = all_table_columns.index(col_id)
                    unique_values = sorted(
                        list(set(str(row[col_index]) for row in original_tree_data if str(row[col_index]).strip()))
                    )
                    combo['values'] = ["-- All --"] + unique_values
                    combo.set('')

                # Prepare manual vehicle code to pass into consolidar_dados
                try:
                    manual_code = int(cod) if cod not in [None, ''] else None
                except Exception:
                    manual_code = cod if cod not in [None, ''] else None

                consolidar_dados(use_manual=modo_manual.get(), manual_veiculo=manual_code)
                
                # Mostra erros/avisos se houver
                erros = obter_erros()
                if erros:
                    # Separa erros e avisos
                    erros_criticos = [e for e in erros if '[ERRO]' in e]
                    avisos = [e for e in erros if '[AVISO]' in e]
                    
                    mensagem = ""
                    if erros_criticos:
                        mensagem += "ERROS ENCONTRADOS:\n" + "\n".join(erros_criticos) + "\n\n"
                    if avisos:
                        mensagem += "AVISOS:\n" + "\n".join(avisos)
                    
                    # Mostra popup com os erros (auto-closing)
                    if erros_criticos:
                        janela.after(0, lambda: show_temporary_message(janela, "Atenção - Problemas Detectados", mensagem, kind="warning", timeout=10000))
                    else:
                        janela.after(0, lambda: show_temporary_message(janela, "Avisos de Processamento", mensagem, kind="info", timeout=10000))

            # --- Stop spinner and show success ---
            loading_label.spinning = False
            janela.after(0, lambda: finalizar_status("Concluído com sucesso!", "#2e8b57"))

        except Exception as e:
            error_msg = str(e)  # Capture error message before list comprehensions shadow 'e'
            adicionar_erro(error_msg, "AVISO")
            # Mostra erros/avisos se houver
            erros = obter_erros()
            if erros:
                # Separa erros e avisos
                erros_criticos = [e for e in erros if '[ERRO]' in e]
                avisos = [e for e in erros if '[AVISO]' in e]
                
                mensagem = ""
                if erros_criticos:
                    mensagem += "ERROS ENCONTRADOS:\n" + "\n".join(erros_criticos) + "\n\n"
                if avisos:
                    mensagem += "AVISOS:\n" + "\n".join(avisos)
                
                # Mostra popup com os erros (auto-closing)
                if erros_criticos:
                    janela.after(0, lambda: show_temporary_message(janela, "Atenção - Problemas Detectados", mensagem, kind="warning", timeout=10000))
                else:
                    janela.after(0, lambda: show_temporary_message(janela, "Avisos de Processamento", mensagem, kind="info", timeout=10000))
            loading_label.spinning = False
            janela.after(0, lambda msg=error_msg: finalizar_status(f"Erro: {msg}", "red"))

    threading.Thread(target=processar, daemon=True).start()


def start_loading():
    spinner_chars = ['|', '/', '--', '\\']
    loading_label.place(relx=0.5, rely=0.5, anchor='center')
    loading_label.lift()
    janela.update_idletasks()

    def spin():
        i = 0
        while getattr(loading_label, "spinning", False):
            loading_label.config(text=f"Processando... {spinner_chars[i % len(spinner_chars)]}")
            i += 1
            janela.update_idletasks()
            threading.Event().wait(0.1)  # short delay for animation

    loading_label.spinning = True
    threading.Thread(target=spin, daemon=True).start()

  
def finalizar_status(msg, color):
    """Atualiza o texto e esconde após 2 segundos"""
    # Check if Flechinha was selected
    flechinha_selected = flechinha_var.get() != ''
    
    if "sucesso" in msg.lower():
        if flechinha_selected:
            loading_label.config(text=msg, fg="#002855", bg="#FFCC00", relief="solid", borderwidth=2)
        else:
            loading_label.config(text=msg, fg="#FFCC00", bg="#2e8b57", relief="solid", borderwidth=2)
    else:
        loading_label.config(text=msg, fg="#FFCC00", bg="#002855", relief="solid", borderwidth=2)
    janela.after(2000, loading_label.place_forget)


footer_frame = Frame(janela, bg="#002855", height=18)
footer_frame.pack(side=BOTTOM, fill=X)
footer_frame.pack_propagate(False)

footer_left = Label(footer_frame, text="DHL → STELLANTIS", 
                    font=("Arial", 7, "bold"), bg="#002855", fg="#FFCC00", 
                    anchor="w", padx=8, pady=0)
footer_left.pack(side=LEFT, fill=Y)

footer_right = Label(footer_frame, text="Developer: Vincent Pernarh", 
                     font=("Arial", 7), bg="#002855", fg="#FFCC00", 
                     anchor="e", padx=8, pady=0)
footer_right.pack(side=RIGHT, fill=Y)

# ------------------- Database Update Check -------------------
# Check and update database files from SharePoint if needed
# This runs after GUI is created so we can show progress in the loading_label

def update_progress_callback(message):
    """Callback to update the loading label with progress messages"""
    loading_label.config(text=message, bg="#002855", fg="#FFCC00")
    loading_label.place(relx=0.5, rely=0.5, anchor='center')
    loading_label.lift()
    janela.update_idletasks()

def check_database_updates():
    """Check and update database files in a thread"""
    try:
        from common.update_database.Update_Manager import check_and_update_files
        
        # Show initial message
        update_progress_callback("Verificando atualizações do banco de dados...")
        
        # Check files and update if older than 5 days
        update_result = check_and_update_files(
            max_age_days=5, 
            silent=False,
            progress_callback=update_progress_callback
        )
        
        if update_result.get("updated"):
            janela.after(0, lambda: finalizar_status("✓ Banco de dados atualizado!", "#2e8b57"))
        else:
            janela.after(0, lambda: finalizar_status("✓ Banco de dados atualizado!", "#2e8b57"))
            
    except Exception as e:
        print(f"⚠️ Aviso: Não foi possível verificar atualizações: {e}")
        janela.after(0, lambda: loading_label.place_forget())

# Start update check in background thread
threading.Thread(target=check_database_updates, daemon=True).start()
# ---------------------------------------------------------------

janela.mainloop()

