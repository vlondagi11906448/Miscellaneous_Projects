import re
import fnmatch
import PyUber
import pandas as pd
import numpy as np
import warnings
from openpyxl.styles import PatternFill, Alignment, Font, Border, Side
from pathlib import Path
import shutil


# Setting Numpy Print Options to Suppress Scientific Notation Output
np.set_printoptions(suppress=True)
pd.set_option('display.max_columns', 30)
pd.set_option('display.width', 120)

# Ignore Warnings
warnings.simplefilter(action="ignore", category=UserWarning)


# =================================================== VARIABLES & CONSTANTS ===================================================
F32_XEUS_CONN_PARAMS = {
    "datasource": "F32_PROD_XEUS",  # Ensure the datasource is specified
    "host": "f32pxap420.f32prod.mfg.intel.com",
    "port": "50001",
    "database": "FEDDB",
    "trusted_connection": "yes"
}

D1D_XEUS_CONN_PARAMS = {
    "datasource": "D1D_PROD_XEUS",  # Ensure the datasource is specified
    "host": "f32pxap420.f32prod.mfg.intel.com",
    "port": "50001",
    "database": "FEDDB",
    "trusted_connection": "yes"
}

ROOT_DIR = "C:/Users/vlondagi/source/repos/Miscellaneous_Projects/LEO_TGR_Lot_Tagging/"

LINE_VIEW_JSON_SRC = "\\\\azshfs.intel.com\\azanalysis$\\1278_MAODATA\\MfgEng\\POTS\\i_lineflow_process_node.json"

LINE_VIEW_JSON = f"{ROOT_DIR}/i_lineflow_process_node.json"

LINE_VIEW_CSV = f"{ROOT_DIR}/POTS_LineView.csv"

RECIPE_DECODER = f"{ROOT_DIR}/LEO_TGR_Recipe_Decoder.xlsx"

POR_DEFECT_MONITOR_LAYERS = f"{ROOT_DIR}/POR_Defect_Monitor_Layers.csv"

JSON_KEYS = ["operation", "oper_short_desc", "segment_day", "layer_name", "area", "module", "ceid", "cqt_text", "cqt_reason", "is_cqt_operation"]

LINE_VIEW_COLS_TO_DROP = ["#", "TL", "UE", "Week", "FLS", "UTP", "Qual", "Inv", "PROD", "No Path", "IP", "PROD IP", "Hold", 
                          "Hot", "Stores", "CS Outs", "CW Outs", "CW Prod Outs", "PS Outs", "DB", "PW Outs", "PW Prod Outs", 
                          "CS CT", "4WK CT", "AVG HAO", "MAX HAO", "CT Goal", "CS", "CW Pace", "Max Tool Hr", "Roads", "# Layers", "ABA"]

AM_MODELS = ["LEO_CU_PRODUCTION", "LEO_NC_PRODUCTION"]

OUTPUT_XLSX = f"{ROOT_DIR}/LEO_TGR_Formatted_Output.xlsx"

OUTPUT_SCHEMA = ["Process_Order", "Segment", "LEO_Operation", "CHEM", "Operation_Long_Description",
                 "Segment_Day", "DefRed_Monitor", "CD", "CD_Oper_Long_Description", "ETEST"]

# Operation -> CHEM overrides; these bypass the recipe decoder pattern matching
# (the RECIPE_NAME is still pulled from AMCT).
CHEM_EXCEPTIONS = {"228321": "CDAP"}

DEFRED_SUFFIXES = {"S", "R", "C"}
DEFRED_REQUIRED_SUFFIXES = {"S", "R"}  # scan + review required; class optional
DEFRED_LONG_DESC_KEYWORDS = ("SCAN", "SCN", "REVIEW", "REV", "CLASS", "CLS")

# -------- DefRed_Monitor POR filtering --------
# True  -> DefRed_Monitor only shows POR defect monitor layers (from the
#          POR_Defect_Monitor_Layers CSV, prefix-matched). Blocks with no POR
#          monitor fall back to their non-POR layers labeled (NON-POR) plus the
#          nearest POR monitor downstream in the same segment labeled
#          (DOWNSTREAM LAYER).
# False -> previous behavior: all complete defred groups shown, no POR filtering.
POR_LAYERS_ONLY = True
DEFRED_NON_POR_LABEL = "(NON-POR)"
DEFRED_DOWNSTREAM_LABEL = "(DOWNSTREAM LAYER)"

OPER_FILL_NO_HASH = "C0F1C8"  # long description does NOT contain '#'
OPER_FILL_HASH = "FBE2D5"     # long description contains '#'
DAY_FILL_QUEUE_TIME = "F08686"  # Segment_Day fill when operation is within a queue time


# =================================================== QUERIES ===================================================

def sql_oper_long_desc(oper_list):
    
    sql_oper_long_desc = f"""
    SELECT 
              o.operation AS operation
             ,Replace(Replace(Replace(Replace(Replace(Replace(o.oper_long_desc,',',';'),chr(9),' '),chr(10),' '),chr(13),' '),chr(34),''''),chr(7),' ') AS oper_long_desc
    FROM 
    F_Operation o
    WHERE
                  o.src_erase_date Is Null  
     AND      o.operation In ({oper_list})"""

    return sql_oper_long_desc


# def sql_cqt_oper_list():
#     sql_cqt_oper_list = f"""
#     SELECT DISTINCT
#           cq1.start_oper AS start_oper
#          ,cq1.end_oper AS end_oper
#          ,cq1.cqt_loop AS cqt_loop
#          ,cq1.oper_list AS oper_list
# FROM 
# F_Lot_CQT_LookAhead cq1
# WHERE
#               cq1.cqt_loop Is Not Null"""

#     return sql_cqt_oper_list


def sql_amct(*args, **kwargs):
    model_name_conditions = [f"am5.am_ldr_modelname LIKE '{model}'" for model in AM_MODELS]

    sql_amct = f"""
            SELECT 
                 modelname AS modelname
                ,objectname AS objectname
                ,operation AS operation
                ,recipe_name AS recipe_name
                ,ct_file AS ct_file
        FROM
        (
        SELECT  
                 am5.am_ldr_modelname AS modelname
                ,am5.am_ldr_objectname AS objectname
                ,am5.operation AS operation
                ,am5.recipe_name AS recipe_name
                ,am5.recipe AS recipe
                ,am5.ct_file AS ct_file
        FROM 
        F_AM_F3 am5
        WHERE
        ({'\n OR '.join(model_name_conditions)})
        AND      am5.ct_file != '*'
        )
        ORDER BY
                    4 Asc
    """

    return sql_amct

# =================================================== FUNCTIONS ===================================================

def run_query(sql, connection_params, print_cols=False, print_head=False, msg=None):
    try:
        # Create a connection object
        connection = PyUber.connect(**connection_params)
        if msg:
            print(msg)
        print("Connection successful")

        # Define your SQL query

        # Use PyUber's cursor to execute query
        cursor = connection.cursor()
        cursor.execute(sql)

        # Fetch the results
        rows = cursor.fetchall()

        # Get column names
        columns = [desc[0] for desc in cursor.description]
        if print_cols:
            print(columns)

        # Convert the results to a Pandas DataFrame
        df = pd.DataFrame(rows, columns=columns)
        if print_head:
            print(df.head())

    except Exception as e:
        print(f"An error occurred: {e}")
        df = pd.DataFrame()

    finally:
        # Ensure the connection is closed
        if connection:
            connection.close()

    return df


def copy_lineview_json(src_path, dest_path):
    try:
        shutil.copy2(src_path, dest_path)
        print(f"Copied {src_path} to {dest_path}")
    except Exception as e:
        print(f"An error occurred while copying JSON file: {e}")


def convert_json_to_csv(json_file, desired_keys):
    desired_keys = desired_keys
    head = ["Oper", "Short Desc", "Day", "FIST Seg", "Area", "Module", "CEID", "CQT Text", "CQT Reason", "Is CQT Operation"]

    df = pd.read_json(json_file)
    df = df[desired_keys]
    df.columns = head
    df.to_csv(f"{ROOT_DIR}/POTS_LineView_from_JSON.csv", index=True)

    return df


# =================================================== OUTPUT FORMATTING ===================================================

def is_tgr_leo(row):
    """True if the row's Module indicates a TGR or LEO operation."""
    module = str(row["Module"])
    return bool(re.search(r"TGR|LEO", module, flags=re.IGNORECASE))


def is_defred_candidate(row):
    """True if the row is a METRO defect-reduction step (Short Desc ends in S/R/C
    and the long description mentions SCAN, REVIEW, or CLASS)."""
    if str(row["Area"]).strip().upper() != "METRO":
        return False
    short_desc = str(row["Short Desc"]).strip()
    if not short_desc or short_desc[-1].upper() not in DEFRED_SUFFIXES:
        return False
    long_desc = str(row["OPER_LONG_DESC"]).upper()
    return any(kw in long_desc for kw in DEFRED_LONG_DESC_KEYWORDS)


def is_cd_candidate(row):
    """True if the row is a LITHO CD measurement step (Module contains 'SEM')."""
    if str(row["Area"]).strip().upper() != "LITHO":
        return False
    return "SEM" in str(row["Module"]).upper()


def is_etest_candidate(row):
    """True if the row is a METRO ETEST step (Module contains 'ECD')."""
    if str(row["Area"]).strip().upper() != "METRO":
        return False
    return "ECD" in str(row["Module"]).upper()


def etest_layer(long_desc):
    """Extract the metal layer token (e.g., 'M3' or 'BM2') from the operation long description."""
    match = re.search(r"\bB?M\d+\b", str(long_desc).upper())
    return match.group(0) if match else "M?"


def format_etest(layers):
    """Format the collected ETEST layers into the multi-line ETEST string.

    layers: dict of {layer: [opers]} in encounter order.
    """
    return "\n".join(f"{layer} ETEST ({', '.join(opers)})" for layer, opers in layers.items())


def build_cqt_oper_set(df_cqt_oper_list):
    """Build the set of operations that fall within a queue time from the
    CQT oper list table (OPER_LIST is a ';'-delimited operation string)."""
    cqt_opers = set()
    for oper_list in df_cqt_oper_list["OPER_LIST"].dropna():
        cqt_opers.update(oper for oper in str(oper_list).split(";") if oper.strip())
    return cqt_opers


def block_has_hash(block):
    """True if any TGR/LEO op in the block has '#' in its long description."""
    return any("#" in str(r["OPER_LONG_DESC"]) for r, _ in block["rows"])


def defred_group_key(short_desc):
    """Group key = Short Desc minus the leading 'M-'/'M*' marker and trailing S/R/C char."""
    key = str(short_desc).strip()
    key = re.sub(r"^[A-Z][-* ]", "", key)  # strip leading 'M-' / 'M*' / 'M ' style prefix
    return key[:-1]


def merge_defred_group_keys(groups):
    """Merge defred groups whose key is another group's key minus its trailing
    S/R/C character. This handles ops like 'M-#8BM2FC' (CLASS) whose short desc
    has no suffix letter: stripping its trailing char yields '#8BM2F', which
    should fold into the '#8BM2FC' group formed by the SCN/REV ops."""
    for key in list(groups.keys()):
        for other in groups:
            if other != key and len(other) == len(key) + 1 \
                    and other.startswith(key) and other[-1].upper() in DEFRED_SUFFIXES:
                for suffix, oper in groups.pop(key).items():
                    groups[other].setdefault(suffix, oper)
                break
    return groups


def compute_complete_defred_keys(df_lineview):
    """Pre-pass over the lineview to find defred groups that contain all of
    S, R, and C. Returns (resolved_map, complete_keys) where resolved_map maps
    each raw group key to its merged target key (per merge_defred_group_keys
    semantics) and complete_keys is the set of merged keys with a full S/R/C set."""
    global_groups = {}
    for _, row in df_lineview.iterrows():
        if not is_defred_candidate(row):
            continue
        key = defred_group_key(row["Short Desc"])
        suffix = str(row["Short Desc"]).strip()[-1].upper()
        global_groups.setdefault(key, set()).add(suffix)

    # Resolve keys that fold into a longer key (key == other key minus trailing S/R/C)
    resolved_map = {}
    for key in global_groups:
        resolved_map[key] = key
        for other in global_groups:
            if other != key and len(other) == len(key) + 1 \
                    and other.startswith(key) and other[-1].upper() in DEFRED_SUFFIXES:
                resolved_map[key] = other
                break

    merged_suffixes = {}
    for key, suffixes in global_groups.items():
        merged_suffixes.setdefault(resolved_map[key], set()).update(suffixes)

    complete_keys = {key for key, suffixes in merged_suffixes.items()
                     if DEFRED_REQUIRED_SUFFIXES.issubset(suffixes)}
    return resolved_map, complete_keys


def build_por_layer_set(df_por_defect_monitor_layers):
    """Build the set of normalized POR defect monitor layer keys (upper-cased,
    '#' stripped) from the POR_Defect_Monitor_Layers CSV."""
    return {str(layer).strip().upper().lstrip("#")
            for layer in df_por_defect_monitor_layers["POR_Defect_Monitor_Layers"].dropna()}


def build_oper_chem_map(df_amct, df_recipe_decoder, exceptions=None):
    """Map each AMCT operation to its (CHEM, RECIPE_NAME) pair.

    CHEM is resolved by matching the AMCT RECIPE_NAME against the decoder's
    wildcard RECIPE_STRING_PATTERN. Operations present in `exceptions`
    ({oper: chem}) use the given chem instead of pattern matching, but still
    pull the RECIPE_NAME from AMCT.
    """
    exceptions = {str(k): v for k, v in (exceptions or {}).items()}
    patterns = [(str(p).strip().upper(), str(c))
                for c, p in zip(df_recipe_decoder["CHEM"], df_recipe_decoder["RECIPE_STRING_PATTERN"])
                if pd.notna(p)]

    chem_map = {}
    for _, row in df_amct.iterrows():
        oper = str(row["OPERATION"]).strip()
        recipe_name = str(row["RECIPE_NAME"]).strip()
        if oper in exceptions:
            chem = exceptions[oper]
        else:
            chem = next((c for p, c in patterns if fnmatch.fnmatch(recipe_name.upper(), p)), "")
        if oper not in chem_map or chem:
            chem_map[oper] = (chem, recipe_name)
    return chem_map


def is_por_defred_key(key, por_keys):
    """True if the defred group key matches a POR defect monitor layer.
    Matching is prefix-tolerant: e.g. key '8V4ESF' matches POR entry '8V4ES'."""
    norm = str(key).strip().upper().lstrip("#")
    return any(norm.startswith(por) for por in por_keys)


def format_defred_monitor(groups, require_full_set=False, por_keys=None, label=""):
    """Format the collected defred groups into the multi-line DefRed_Monitor string.

    groups: dict of {group_key: {suffix: oper}} in encounter order.
    require_full_set: if True, only keep groups containing both S and R (C optional).
    por_keys: if given, only keep groups whose key matches a POR defect monitor layer.
    label: optional label appended to each line (e.g. '(NON-POR)').
    """
    lines = []
    for key, suffix_map in groups.items():
        if por_keys is not None and not is_por_defred_key(key, por_keys):
            continue
        if require_full_set and not DEFRED_REQUIRED_SUFFIXES.issubset(suffix_map.keys()):
            continue
        if set(suffix_map.keys()) == {"C"}:
            continue  # classify-only group with no scan/review step -> dropped
        opers = [str(suffix_map[s]) for s in ("S", "R", "C") if s in suffix_map]
        suffix_label = f" {label}" if label else ""
        lines.append(f"{len(lines) + 1}.) {key} - ({', '.join(opers)}){suffix_label}")
    return "\n".join(lines)


def build_output_table(df_lineview, cqt_opers=None, require_full_set=False, chem_map=None, por_keys=None):
    """Build the formatted output table from the processed lineview DataFrame.

    Walks the lineview rows in process order:
      - TGR/LEO rows in the same FIST Seg form a block as long as no METRO
        defred step occurs between them (other intermediate ops like LITHO,
        PC, ETCH do not break the run); all ops in the block share the same
        DefRed_Monitor content.
      - METRO defred rows attach to the most recent TGR/LEO block in the same
        segment, and end the current run. If no preceding block exists in the
        segment, they are dropped.
      - cqt_opers: set of operations within a queue time (from F_Lot_CQT_LookAhead);
        TGR/LEO ops in this set are flagged In_Queue.
      - chem_map: {oper: (chem, recipe_name)} from AMCT/recipe decoder.
      - por_keys: set of POR defect monitor layer keys (or None to disable POR
        filtering). When active, only POR defred groups attach to blocks and
        break runs; non-POR groups are collected separately and used as a
        labeled fallback for blocks without a POR monitor, together with the
        nearest POR monitor downstream in the same segment.
    """
    cqt_opers = cqt_opers or set()
    chem_map = chem_map or {}
    blocks = []           # each block: {"segment", "rows": [lineview rows], "groups": {key: {suffix: oper}}, "cd": [(oper, long_desc)]}
    current_block = None  # block currently accepting TGR/LEO rows (contiguous run)
    last_block_by_segment = {}
    etest_pending = []     # blocks awaiting their ETEST step (across segments)
    etest_last_group = []  # blocks that received the most recent ETEST step

    # When all three S/R/C steps are required, exclude incomplete defred groups
    # BEFORE the walk so they neither break TGR/LEO runs nor attach to blocks.
    if require_full_set:
        defred_resolved_map, defred_complete_keys = compute_complete_defred_keys(df_lineview)

    for _, row in df_lineview.iterrows():
        segment = row["FIST Seg"]

        if is_tgr_leo(row):
            # Queue-time flag applies only to the TGR/LEO operation itself
            in_queue = str(row["Oper"]) in cqt_opers
            if current_block is not None and current_block["segment"] == segment:
                current_block["rows"].append((row, in_queue))
            else:
                current_block = {"segment": segment, "rows": [(row, in_queue)], "groups": {}, "nonpor_groups": {}, "cd": [], "etest": {}}
                blocks.append(current_block)
                etest_pending.append(current_block)
            last_block_by_segment[segment] = current_block
            continue

        if is_defred_candidate(row):
            key = defred_group_key(row["Short Desc"])

            # Incomplete groups are treated like ordinary intermediate ops:
            # they do not break the TGR/LEO run and do not attach to a block.
            if require_full_set and defred_resolved_map.get(key, key) not in defred_complete_keys:
                continue

            # Non-POR defred steps are treated like ordinary intermediate ops
            # (they do not break the TGR/LEO run), but they are collected on
            # the block as a labeled (NON-POR) fallback for blocks that end up
            # with no POR monitor.
            if por_keys is not None:
                resolved_key = defred_resolved_map.get(key, key) if require_full_set else key
                if not (is_por_defred_key(key, por_keys) or is_por_defred_key(resolved_key, por_keys)):
                    block = last_block_by_segment.get(segment)
                    if block is not None:
                        suffix = str(row["Short Desc"]).strip()[-1].upper()
                        block["nonpor_groups"].setdefault(key, {})[suffix] = row["Oper"]
                    continue

            # A metro defred step ends the current TGR/LEO run; any TGR/LEO op
            # after this point starts a new block. Other intermediate ops
            # (LITHO, PC, ETCH, etc.) do NOT break the run.
            current_block = None

            block = last_block_by_segment.get(segment)
            if block is None:
                continue  # metro group precedes any TGR/LEO op in this segment -> dropped
            suffix = str(row["Short Desc"]).strip()[-1].upper()
            # Groups are keyed by prefix so out-of-order metro steps still merge
            block["groups"].setdefault(key, {})[suffix] = row["Oper"]
            continue

        if is_cd_candidate(row):
            # LITHO CD steps do NOT break the TGR/LEO run; attach to the most
            # recent TGR/LEO block in the same segment.
            block = last_block_by_segment.get(segment)
            if block is None:
                continue  # CD step precedes any TGR/LEO op in this segment -> dropped
            block["cd"].append((str(row["Oper"]), str(row["OPER_LONG_DESC"])))
            continue

        if is_etest_candidate(row):
            # Ad hoc ETEST steps are ignored entirely: steps in NN* segments,
            # or steps whose long description has no identifiable Mx/BMx layer.
            if str(segment).startswith("NN") or etest_layer(row["OPER_LONG_DESC"]) == "M?":
                continue

            # An ETEST (METRO ECD) step closes out ALL preceding TGR/LEO blocks
            # since the previous ETEST step (across segments), but only blocks
            # whose operations contain '#' belong to an ETEST group. If no new
            # blocks exist (back-to-back ETEST steps), it joins the group
            # assigned by the previous ETEST step.
            if etest_pending:
                targets = [b for b in etest_pending if block_has_hash(b)]
                etest_pending.clear()
                if targets:
                    etest_last_group = targets
            else:
                targets = etest_last_group
            if not targets:
                continue  # ETEST step precedes any '#' TGR/LEO op -> dropped
            layer = etest_layer(row["OPER_LONG_DESC"])
            for block in targets:
                block["etest"].setdefault(layer, []).append(str(row["Oper"]))

    # Build output rows. First pass: each block's POR defred monitor string
    # (when por_keys is None, "groups" holds all defred groups -> previous behavior).
    defred_strs = [format_defred_monitor(merge_defred_group_keys(block["groups"]), require_full_set=require_full_set)
                   for block in blocks]

    out_rows = []
    process_order = 1
    for block_idx, block in enumerate(blocks):
        defred_str = defred_strs[block_idx]

        # Fallback for blocks with no POR monitor: show the block's non-POR
        # layers labeled (NON-POR) plus the nearest POR monitor downstream in
        # the same segment labeled (DOWNSTREAM LAYER).
        if por_keys is not None and not defred_str:
            parts = []
            nonpor_str = format_defred_monitor(merge_defred_group_keys(block["nonpor_groups"]),
                                               require_full_set=require_full_set, label=DEFRED_NON_POR_LABEL)
            if nonpor_str:
                parts.append(nonpor_str)
            downstream_str = next((s for b, s in zip(blocks[block_idx + 1:], defred_strs[block_idx + 1:])
                                   if s and b["segment"] == block["segment"]), "")
            if downstream_str:
                parts.append("\n".join(f"{line} {DEFRED_DOWNSTREAM_LABEL}" for line in downstream_str.split("\n")))
            defred_str = "\n".join(parts)

        cd_str = "\n".join(oper for oper, _ in block["cd"])
        cd_desc_str = "\n".join(desc for _, desc in block["cd"])
        etest_str = format_etest(block["etest"])
        if not etest_str and block_has_hash(block):
            # '#' blocks with no associated ETEST scan are end-of-line
            etest_str = "EOL ETEST"
        for row, in_queue in block["rows"]:
            chem, _ = chem_map.get(str(row["Oper"]).strip(), ("", ""))
            out_rows.append({
                "Process_Order": process_order,
                "Segment": row["FIST Seg"],
                "LEO_Operation": row["Oper"],
                "CHEM": chem,
                "Operation_Long_Description": row["OPER_LONG_DESC"],
                "Segment_Day": row["Day"],
                "DefRed_Monitor": defred_str,
                "CD": cd_str,
                "CD_Oper_Long_Description": cd_desc_str,
                "ETEST": etest_str,
                "In_Queue": in_queue,
            })
            process_order += 1

    return pd.DataFrame(out_rows, columns=OUTPUT_SCHEMA + ["In_Queue"])


def write_formatted_output(df_output, output_path):
    """Write the output table to Excel with formatting:
      - LEO_Operation cells colored by whether the long description contains '#'
      - Adjacent identical (non-empty) DefRed_Monitor cells merged
    """
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df_output[OUTPUT_SCHEMA].to_excel(writer, sheet_name="LEO_TGR_Formatted", index=False)
        ws = writer.sheets["LEO_TGR_Formatted"]

        oper_col = OUTPUT_SCHEMA.index("LEO_Operation") + 1
        long_desc_col = OUTPUT_SCHEMA.index("Operation_Long_Description") + 1
        day_col = OUTPUT_SCHEMA.index("Segment_Day") + 1
        defred_col = OUTPUT_SCHEMA.index("DefRed_Monitor") + 1
        cd_col = OUTPUT_SCHEMA.index("CD") + 1
        cd_desc_col = OUTPUT_SCHEMA.index("CD_Oper_Long_Description") + 1
        etest_col = OUTPUT_SCHEMA.index("ETEST") + 1

        fill_no_hash = PatternFill(start_color=OPER_FILL_NO_HASH, end_color=OPER_FILL_NO_HASH, fill_type="solid")
        fill_hash = PatternFill(start_color=OPER_FILL_HASH, end_color=OPER_FILL_HASH, fill_type="solid")
        multiline_alignment = Alignment(wrap_text=True, vertical="center")
        header_font = Font(bold=True)
        thin = Side(style="thin")
        all_borders = Border(left=thin, right=thin, top=thin, bottom=thin)

        first_data_row = 2
        last_row = ws.max_row
        last_col = len(OUTPUT_SCHEMA)

        # Bold header and apply all borders to the entire table
        for cell in ws[1]:
            cell.font = header_font
        for row_idx in range(1, last_row + 1):
            for col_idx in range(1, last_col + 1):
                ws.cell(row=row_idx, column=col_idx).border = all_borders

        # Color LEO_Operation cells based on '#' in the long description
        for row_idx in range(first_data_row, last_row + 1):
            long_desc = str(ws.cell(row=row_idx, column=long_desc_col).value or "")
            oper_cell = ws.cell(row=row_idx, column=oper_col)
            oper_cell.fill = fill_hash if "#" in long_desc else fill_no_hash

        # Color Segment_Day cells for operations within a queue time
        fill_queue = PatternFill(start_color=DAY_FILL_QUEUE_TIME, end_color=DAY_FILL_QUEUE_TIME, fill_type="solid")
        for offset, in_queue in enumerate(df_output["In_Queue"].tolist()):
            if in_queue:
                ws.cell(row=first_data_row + offset, column=day_col).fill = fill_queue

        # Merge adjacent identical (non-empty) cells in the multi-line columns
        for merge_col in (defred_col, cd_col, cd_desc_col, etest_col):
            merge_start = None
            prev_value = None
            for row_idx in range(first_data_row, last_row + 2):  # +2 to flush the final run
                value = ws.cell(row=row_idx, column=merge_col).value if row_idx <= last_row else None
                if value != prev_value or row_idx > last_row:
                    if merge_start is not None and prev_value not in (None, "") and row_idx - merge_start > 1:
                        ws.merge_cells(start_row=merge_start, start_column=merge_col,
                                       end_row=row_idx - 1, end_column=merge_col)
                    merge_start = row_idx
                    prev_value = value

            # Wrap and center the multi-line column
            for row_idx in range(first_data_row, last_row + 1):
                ws.cell(row=row_idx, column=merge_col).alignment = multiline_alignment

        # Auto-fit column widths (longest line of any cell in the column)
        for col_idx in range(1, last_col + 1):
            max_len = 0
            for row_idx in range(1, last_row + 1):
                value = ws.cell(row=row_idx, column=col_idx).value
                if value is None:
                    continue
                for line in str(value).split("\n"):
                    max_len = max(max_len, len(line))
            ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = max_len + 3

        # Auto-fit row heights based on the max line count in each row
        line_height = 15
        for row_idx in range(first_data_row, last_row + 1):
            max_lines = 1
            for col_idx in range(1, last_col + 1):
                value = ws.cell(row=row_idx, column=col_idx).value
                if value is not None:
                    max_lines = max(max_lines, str(value).count("\n") + 1)
            ws.row_dimensions[row_idx].height = max_lines * line_height


def main():
    # Copy the input file to the output file path before processing, so that the output file is always created even if an error occurs
    copy_lineview_json(LINE_VIEW_JSON_SRC, LINE_VIEW_JSON)
    
    # Read in Lineview CSV and Preprocess
    # df_lineview = pd.read_csv(LINE_VIEW_CSV)
    df_lineview = convert_json_to_csv(LINE_VIEW_JSON, JSON_KEYS)

    # Drop Unnecessary Columns
    # df_lineview = df_lineview.drop(labels=LINE_VIEW_COLS_TO_DROP, axis=1)

    # Drop Rework Segments (Segment names starting with RW)
    df_lineview = df_lineview[~df_lineview["FIST Seg"].astype(str).str.startswith("RW")]
    # df_lineview = df_lineview[~df_lineview["layer_name"].astype(str).str.startswith("RW")]

    # Generate Operation List for SQL Query
    oper_list = df_lineview["Oper"].to_list()
    oper_list = ", ".join(f"'{oper}'" for oper in oper_list)

    # Run SQL Query to Obtain Operation Long Description
    df_oper_long_desc = run_query(sql_oper_long_desc(oper_list=oper_list), F32_XEUS_CONN_PARAMS, msg="Obtaining Operation Long Description...")

    # Convert Operation columns to String for Merging DataFrames
    df_lineview["Oper"] = df_lineview["Oper"].astype(str)
    df_oper_long_desc["OPERATION"] = df_oper_long_desc["OPERATION"].astype(str)
    
    # Merge DataFrames to Obtain Oper Long Description on Lineview CSV
    df_lineview = pd.merge(df_lineview, df_oper_long_desc[["OPERATION", "OPER_LONG_DESC"]], left_on="Oper", right_on="OPERATION", how="left")

    # Clean up DataFrame for Analysis
    df_lineview = df_lineview.dropna(subset=["OPERATION"])
    df_lineview = df_lineview.drop(columns=["OPERATION"])

    df_lineview.to_excel(f"{ROOT_DIR}/POTS_LineView_Processed.xlsx", sheet_name="Lineview_Processed")

    # Build CQT Operlist
    # df_f32_cqt_oper_list = run_query(sql_cqt_oper_list(), F32_XEUS_CONN_PARAMS, msg="Obtaining F32 CQT Operlist...")
    # df_d1d_cqt_oper_list = run_query(sql_cqt_oper_list(), D1D_XEUS_CONN_PARAMS, msg="Obtaining D1D CQT Operlist...")

    # df_cqt_oper_list = pd.concat([df_f32_cqt_oper_list, df_d1d_cqt_oper_list], ignore_index=True)

    # cqt_opers = build_cqt_oper_set(df_cqt_oper_list)
    
    cqt_opers = set(df_lineview[df_lineview["Is CQT Operation"] == "Y"]["Oper"].to_list())

    # Run SQL Query to Obtain AMCT Reference
    df_amct = run_query(sql_amct(), F32_XEUS_CONN_PARAMS, msg="Obtaining AMCT Reference...")

    # Read in Recipe Decoder
    df_recipe_decoder = pd.read_excel(RECIPE_DECODER, index_col=None)

    # Read in POR Defect Monitor Layers
    df_por_defect_monitor_layers = pd.read_csv(POR_DEFECT_MONITOR_LAYERS, index_col=None)

    # Map Operations to CHEM / RECIPE_NAME via the Recipe Decoder (with exceptions override)
    df_amct["OPERATION"] = df_amct["OPERATION"].astype(str)
    chem_map = build_oper_chem_map(df_amct, df_recipe_decoder, exceptions=CHEM_EXCEPTIONS)

    # Restrict DefRed Monitors to POR Defect Monitor Layers (or disable via POR_LAYERS_ONLY)
    por_keys = build_por_layer_set(df_por_defect_monitor_layers) if POR_LAYERS_ONLY else None

    # Build Formatted Output Table (LEO/TGR Operations with DefRed Monitor Groups)
    df_output = build_output_table(df_lineview, cqt_opers=cqt_opers, require_full_set=True,
                                   chem_map=chem_map, por_keys=por_keys)

    write_formatted_output(df_output, OUTPUT_XLSX)
    print(f"Wrote {len(df_output)} rows to {OUTPUT_XLSX}")



if __name__ == "__main__":
    main()

   