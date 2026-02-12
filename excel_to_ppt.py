import streamlit as st
import pandas as pd
import re
import io
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR  # <--- Added MSO_ANCHOR

# ==========================================
# 1. HARDCODED MAPPING DATA
# ==========================================

CSV_240M_6C = """Sierra Column Name,Indicator
AQ,360C
AT,120C
AW,30C
AZ,240C
BC,1000C
BF,500C
BU,20C
BI,12C
BL,60C
BO,15C
BR,5C
AA,5MA
AC,10MA
AG,20MA
AE,15MA
AI,30MA
AK,50MA
AM,100MA
BV,ATR
BX,ADX
B,Open 
C,High
D,Low
E,Close
CB,5C High
CC,5C Low
CD,5C High - ATR
CE,5C Low + ATR
CF,20C High
CG,20C Low
CH,20C High - ATR
CI,20C Low + ATR
BZ,15/5
CL,15/5
BY,30/ATR
CA,5/ATR
BW,12/ATR
AL,360/120
AJ,120/30
AH,240/120
AF,360/ATR
AD,120/ATR
AB,1000/500
CK,1000/ATR
DJ,CROSSOVER PROFIT IN ATR
DK,HIGH VOL LONG MA PROFIT LESS THAN ATR
DL,HIGH VOL SHORT MA PROFIT LESS THAN ATR
DM,LOW VOL LONG MA PROFIT LESS THAN ATR
DN,LOW VOL SHORT MA PROFIT LESS THAN ATR
CJ,(360C-120C)/ATR"""

CSV_240M_5C = """Sierra Column Name,Indicator
AQ,300C
AT,100C
AW,25C
AZ,200C
BC,800C
BF,400C
BU,20C
BI,12C
BL,50C
BO,15C
BR,5C
AA,5MA
AC,10MA
AG,20MA
AE,15MA
AI,30MA
AK,50MA
AM,100MA
BV,ATR
BX,ADX
B,Open 
C,High
D,Low
E,Close
CB,5C High
CC,5C Low
CD,5C High - ATR
CE,5C Low + ATR
CF,20C High
CG,20C Low
CH,20C High - ATR
CI,20C Low + ATR
BZ,15/5
CL,15/5
BY,25/ATR
CA,5/ATR
BW,12/ATR
AL,300/100
AJ,100/25
AH,200/100
AF,300/ATR
AD,100/ATR
AB,800/400
CK,800/ATR
DJ,CROSSOVER PROFIT IN ATR
DK,HIGH VOL LONG MA PROFIT LESS THAN ATR
DL,HIGH VOL SHORT MA PROFIT LESS THAN ATR
DM,LOW VOL LONG MA PROFIT LESS THAN ATR
DN,LOW VOL SHORT MA PROFIT LESS THAN ATR
CJ,(300C-100C)/ATR"""

CSV_240M_4C = """Sierra Column Name,Indicator
AQ,240C
AT,80C
AW,20C
AZ,160C
BC,600C
BF,300C
BU,20C
BI,12C
BL,40C
BO,15C
BR,5C
AA,5MA
AC,10MA
AG,20MA
AE,15MA
AI,30MA
AK,50MA
AM,100MA
BV,ATR
BX,ADX
B,Open 
C,High
D,Low
E,Close
CB,5C High
CC,5C Low
CD,5C High - ATR
CE,5C Low + ATR
CF,20C High
CG,20C Low
CH,20C High - ATR
CI,20C Low + ATR
BZ,15/5
CL,15/5
BY,20/ATR
CA,5/ATR
BW,12/ATR
AL,240/80
AJ,80/20
AH,160/80
AF,240/ATR
AD,80/ATR
AB,600/300
CK,600/ATR
DJ,CROSSOVER PROFIT IN ATR
DK,HIGH VOL LONG MA PROFIT LESS THAN ATR
DL,HIGH VOL SHORT MA PROFIT LESS THAN ATR
DM,LOW VOL LONG MA PROFIT LESS THAN ATR
DN,LOW VOL SHORT MA PROFIT LESS THAN ATR
CJ,(240C-80C)/ATR"""

CSV_240M_3C = """Sierra Column Name,Indicator
AQ,180C
AT,60C
AW,15C
AZ,120C
BC,500C
BF,250C
BU,20C
BI,12C
BL,30C
BO,15C
BR,5C
AA,5MA
AC,10MA
AG,20MA
AE,15MA
AI,30MA
AK,50MA
AM,100MA
BV,ATR
BX,ADX
B,Open 
C,High
D,Low
E,Close
CB,5C High
CC,5C Low
CD,5C High - ATR
CE,5C Low + ATR
CF,20C High
CG,20C Low
CH,20C High - ATR
CI,20C Low + ATR
BZ,15/5
CL,15/5
BY,15/ATR
CA,5/ATR
BW,12/ATR
AL,180/60
AJ,60/15
AH,120/60
AF,180/ATR
AD,60/ATR
AB,500/250
CK,500/ATR
DJ,CROSSOVER PROFIT IN ATR
DK,HIGH VOL LONG MA PROFIT LESS THAN ATR
DL,HIGH VOL SHORT MA PROFIT LESS THAN ATR
DM,LOW VOL LONG MA PROFIT LESS THAN ATR
DN,LOW VOL SHORT MA PROFIT LESS THAN ATR
CJ,(180C-60C)/ATR"""

CSV_DAILY = """Sierra Column Name,Indicator
AQ,150C
AT,60C
AW,15C
AZ,120C
BC,500C
BF,200C
BU,20C
BI,10C
BL,60C
BO,15C
BR,5C
AA,5MA
AC,10MA
AG,20MA
AE,15MA
AI,30MA
AK,50MA
AM,100MA
BV,ATR
BX,ADX
B,Open 
C,High
D,Low
E,Close
CB,5C High
CC,5C Low
CD,5C High - ATR
CE,5C Low + ATR
CF,20C High
CG,20C Low
CH,20C High - ATR
CI,20C Low + ATR
BZ,15/5
CL,15/5
BY,15/ATR
CA,5/ATR
BW,10/ATR
AL,150/60
AJ,60/15
AH,120/60
AF,150/ATR
AD,60/ATR
AB,500/200
CK,500/ATR
DJ,CROSSOVER PROFIT IN ATR
DK,HIGH VOL LONG MA PROFIT LESS THAN ATR
DL,HIGH VOL SHORT MA PROFIT LESS THAN ATR
DM,LOW VOL LONG MA PROFIT LESS THAN ATR
DN,LOW VOL SHORT MA PROFIT LESS THAN ATR
CJ,(150C-60C)/ATR"""

# ==========================================
# 2. LOGIC FUNCTIONS (Core Strategy)
# ==========================================

def get_mappings():
    return {
        "240M_6C": pd.read_csv(io.StringIO(CSV_240M_6C)),
        "240M_5C": pd.read_csv(io.StringIO(CSV_240M_5C)),
        "240M_4C": pd.read_csv(io.StringIO(CSV_240M_4C)),
        "240M_3C": pd.read_csv(io.StringIO(CSV_240M_3C)),
        "DAILY": pd.read_csv(io.StringIO(CSV_DAILY))
    }

def create_lookup(df):
    return dict(zip(df['Sierra Column Name'].str.strip(), df['Indicator'].str.strip()))

def translate_expression(expr, mapping):
    def replacer(match):
        col_letters = match.group(1)
        return mapping.get(col_letters, col_letters)
    text = re.sub(r"\b([A-Z]+)[0-9]+\b", replacer, expr)
    text = text.replace("<", " < ").replace(">", " > ").replace("=", " = ")
    return text

def find_missing_columns(formula, mapping):
    if not formula: return []
    refs = re.findall(r"\b([A-Z]+)[0-9]+\b", formula)
    unique_refs = sorted(list(set(refs)))
    missing = [r for r in unique_refs if r not in mapping]
    return missing

def extract_if_components(formula_str):
    if not formula_str.startswith("IF(") or not formula_str.endswith(")"):
        return None
    content = formula_str[3:-1]
    parts, curr, depth = [], [], 0
    for char in content:
        if char == '(': depth += 1
        elif char == ')': depth -= 1
        if char == ',' and depth == 0:
            parts.append("".join(curr))
            curr = []
        else:
            curr.append(char)
    parts.append("".join(curr))
    if len(parts) == 2: parts.append("")
    if len(parts) > 3: parts = [parts[0], parts[1], ",".join(parts[2:])]
    return parts

def parse_logic_block(block_str, mapping, pos_col="CU"):
    rules = []
    block_str = block_str.strip()
    if not block_str or block_str in ['""', '0']: return rules

    components = extract_if_components(block_str)
    if components:
        cond_raw, signal_raw, else_block = components
        cond_inner = cond_raw
        if cond_inner.startswith("AND(") and cond_inner.endswith(")"):
            cond_inner = cond_inner[4:-1]
        
        raw_conditions = []
        curr, depth = "", 0
        for c in cond_inner:
            if c == '(': depth += 1
            elif c == ')': depth -= 1
            if c == ',' and depth == 0:
                raw_conditions.append(curr)
                curr = ""
            else:
                curr += c
        raw_conditions.append(curr)
        
        ma_conds = []
        filter_conds = []
        is_trailing = False
        
        for rc in raw_conditions:
            if re.search(rf"\b{pos_col}[0-9]+\b", rc):
                is_trailing = True
                continue 
            trans_text = translate_expression(rc, mapping)
            is_ma_related = "MA" in trans_text
            if is_ma_related:
                ma_conds.append(trans_text)
            else:
                filter_conds.append(trans_text)

        signal = signal_raw.strip()
        if signal in ['1', '-1']:
            rules.append({
                'signal': int(signal),
                'is_trailing': is_trailing,
                'mas': ma_conds,
                'filters': filter_conds
            })
            
        rules.extend(parse_logic_block(else_block, mapping, pos_col))
        
    return rules

def format_zone_output(rules, signal_type):
    entries = [r for r in rules if r['signal'] == signal_type and not r['is_trailing']]
    trailing = [r for r in rules if r['signal'] == signal_type and r['is_trailing']]
    lines = []
    if entries:
        for e in entries:
            all_conditions = e['mas'] + e['filters']
            if all_conditions:
                lines.append(f"MAs and Filters: {', '.join(all_conditions)}")
    if trailing:
        for t in trailing:
            items = t['mas'] + t['filters']
            if items:
                lines.append(f"Trailed through: {', '.join(items)}")
    return lines

# ==========================================
# 3. GRID PROCESSING FUNCTIONS (New)
# ==========================================

def process_grid_text(raw_text):
    """
    Parses the copy-pasted grid text into a structured dictionary.
    Handles the 3 blocks: Lots, Targets, Stops.
    """
    if not raw_text or not raw_text.strip():
        return None

    lines = [line.strip() for line in raw_text.split('\n') if line.strip()]
    
    # Identify Section Headers
    try:
        idx_lots = -1
        idx_tgt = -1
        idx_stop = -1
        
        for i, l in enumerate(lines):
            lower_l = l.lower()
            if "vol lot" in lower_l and idx_lots == -1: idx_lots = i
            elif "target multiplier" in lower_l and idx_tgt == -1: idx_tgt = i
            elif "stop multiplier" in lower_l and idx_stop == -1: idx_stop = i
            
        if idx_lots == -1 or idx_tgt == -1 or idx_stop == -1:
            return None # Cannot find structure
            
    except Exception:
        return None

    def parse_block(block_lines):
        data = []
        for line in block_lines:
            parts = line.split()
            # Expecting pairs of (Index, Value). Minimum 4 pairs = 8 cols
            if len(parts) >= 8:
                try:
                    row = [float(x) for x in parts[:8]]
                    data.append(row)
                except ValueError:
                    continue
        return data

    block_lots = parse_block(lines[idx_lots+1 : idx_tgt])
    block_tgt = parse_block(lines[idx_tgt+1 : idx_stop])
    block_stop = parse_block(lines[idx_stop+1 :])

    # Structure: { level_abs_index: { 'LH':{...}, 'LL':{...}, 'SH':{...}, 'SL':{...} } }
    levels = {}

    def get_level(lvl):
        # We normalize index to int for key lookup
        lvl_key = int(abs(lvl))
        if lvl_key not in levels:
            levels[lvl_key] = {
                'LH': {'Lot':0, 'Tgt':0, 'Stop':0},
                'LL': {'Lot':0, 'Tgt':0, 'Stop':0},
                'SH': {'Lot':0, 'Tgt':0, 'Stop':0},
                'SL': {'Lot':0, 'Tgt':0, 'Stop':0}
            }
        return levels[lvl_key]

    # --- BLOCK 1: LOTS ---
    # Col Order: LH(0-1), LL(2-3), SH(4-5), SL(6-7)
    for row in block_lots:
        # Use abs(index) to match rows across blocks
        get_level(row[0])['LH']['Lot'] = row[1]
        get_level(row[2])['LL']['Lot'] = row[3]
        get_level(row[4])['SH']['Lot'] = row[5]
        get_level(row[6])['SL']['Lot'] = row[7]

    # --- BLOCK 2: TARGETS ---
    # MAPPING CHANGE for Sections 2 & 3:
    # Cols 1-2 (0-1): Long Low Vol (LL)
    # Cols 3-4 (2-3): Short Low Vol (SL)
    # Cols 5-6 (4-5): Long High Vol (LH)
    # Cols 7-8 (6-7): Short High Vol (SH)
    for row in block_tgt:
        get_level(row[0])['LL']['Tgt'] = row[1]
        get_level(row[2])['SL']['Tgt'] = row[3]
        get_level(row[4])['LH']['Tgt'] = row[5]
        get_level(row[6])['SH']['Tgt'] = row[7]

    # --- BLOCK 3: STOPS ---
    # Same mapping as Targets
    for row in block_stop:
        get_level(row[0])['LL']['Stop'] = row[1]
        get_level(row[2])['SL']['Stop'] = row[3]
        get_level(row[4])['LH']['Stop'] = row[5]
        get_level(row[6])['SH']['Stop'] = row[7]

    return levels

def format_grid_output(levels_data):
    if not levels_data:
        return "No valid grid data found."
    
    output_lines = []
    
    # Order of display
    subsections = [
        ("Long High Volatility", 'LH'),
        ("Long Low Volatility", 'LL'),
        ("Short High Volatility", 'SH'),
        ("Short Low Volatility", 'SL')
    ]
    
    # Sort keys: 1-10 then 0
    keys = sorted([k for k in levels_data.keys() if k != 0])
    if 0 in levels_data:
        keys.append(0)
        
    for title, key in subsections:
        output_lines.append(title.upper())
        output_lines.append("-" * 40)
        
        has_entries = False
        for idx in keys:
            data = levels_data[idx][key]
            
            # Condition: Only consider non-zero Lots
            if data['Lot'] != 0:
                has_entries = True
                
                # Calculate Risk Reward
                rr = 0.0
                if data['Stop'] != 0:
                    rr = data['Tgt'] / data['Stop']
                
                line = (f"Entry (Index {idx}) : Currency Risk: {int(data['Lot'])}, "
                        f"Target ATR: {data['Tgt']}, Stop ATR: {data['Stop']}, "
                        f"Risk Reward: {rr:.2f}")
                output_lines.append(line)
        
        if not has_entries:
            output_lines.append("No entries (Risk is 0)")
        
        output_lines.append("") # spacer
        
    return "\n".join(output_lines)

# ==========================================
# 4. APP UI
# ==========================================

def main():
    st.set_page_config(layout="wide", page_title="Strategy Logic Mapper")
    
    # --- Sidebar ---
    st.sidebar.header("Configuration")
    pos_col = st.sidebar.text_input("Position Check Column", value="CU", help="Column for Trailing Logic.")
    st.sidebar.markdown("---")
    num_formulas = st.sidebar.number_input("Number of Formulas", min_value=1, max_value=50, value=1, step=1)

    # --- Main ---
    st.title("Excel Strategy Decoder + Grid Processor")
    st.markdown("Enter Formula and Grid Data below.")
    
    mappings_raw = get_mappings()
    mapping_names = list(mappings_raw.keys())
    
    user_inputs = []
    user_defined_map = {}
    
    for i in range(int(num_formulas)):
        with st.expander(f"Entry #{i+1}", expanded=(i==0)):
            c1, c2, c3, c4 = st.columns(4)
            with c1: prod_name = st.text_input(f"Product Name #{i+1}", key=f"prod_{i}")
            with c2: asset_class = st.text_input(f"Asset Class #{i+1}", key=f"asset_{i}")
            with c3: timeframe = st.text_input(f"Timeframe #{i+1}", key=f"tf_{i}")
            with c4: map_sel = st.selectbox(f"Mapping for #{i+1}", mapping_names, key=f"map_{i}")
            
            f_text = st.text_area(f"Paste Excel Formula #{i+1}", height=100, key=f"form_{i}")
            
            # NEW: Grid Data Input
            g_text = st.text_area(f"Paste Grid Data #{i+1}", height=150, key=f"grid_{i}", 
                                  placeholder="Long side High vol lot...")

            if f_text:
                current_map = create_lookup(mappings_raw[map_sel])
                missing = find_missing_columns(f_text, current_map)
                if missing:
                    st.warning(f"**Missing Columns in Formula #{i+1}:**")
                    cm = st.columns(4)
                    for idx, col_code in enumerate(missing):
                        with cm[idx % 4]:
                            val = st.text_input(f"Define '{col_code}'", value=col_code, key=f"miss_{i}_{col_code}")
                            user_defined_map[f"{i}_{col_code}"] = val
            
            user_inputs.append({
                "id": i+1,
                "formula": f_text,
                "grid_text": g_text,
                "mapping_name": map_sel,
                "product": prod_name,
                "asset": asset_class,
                "timeframe": timeframe
            })

    if st.button("Generate Logic & PPT", type="primary"):
        prs = Presentation()
        full_text_output = []
        processed_any = False
        
        for entry in user_inputs:
            # We allow processing even if formula is empty, IF grid is present (though usually both needed)
            if not entry['formula'] and not entry['grid_text']:
                continue
            
            processed_any = True
            
            # --- 1. PROCESS FORMULA ---
            entry_logic_blob = "No Formula Provided"
            if entry['formula']:
                map_name = entry['mapping_name']
                idx = entry['id'] - 1
                base_map = create_lookup(mappings_raw[map_name])
                
                # Custom mappings
                specific_map = {}
                possible_missing = find_missing_columns(entry['formula'], base_map)
                for m in possible_missing:
                    key = f"{idx}_{m}"
                    if key in user_defined_map:
                        specific_map[m] = user_defined_map[key]
                final_map = {**base_map, **specific_map}
                
                clean_formula = entry['formula'].strip().lstrip('=')
                comps = extract_if_components(clean_formula)
                
                if comps:
                    regime_cond_raw, hv_block, lv_block = comps
                    regime_text = translate_expression(regime_cond_raw, final_map)
                    hv_rules = parse_logic_block(hv_block, final_map, pos_col)
                    lv_rules = parse_logic_block(lv_block, final_map, pos_col)
                    
                    hv_long = format_zone_output(hv_rules, 1)
                    hv_short = format_zone_output(hv_rules, -1)
                    lv_long = format_zone_output(lv_rules, 1)
                    lv_short = format_zone_output(lv_rules, -1)
                    
                    # Logic Text Construction
                    l_lines = []
                    l_lines.append(f"LOGIC BREAKDOWN: {entry['product']} | {entry['asset']} | {entry['timeframe']}")
                    l_lines.append("="*60)
                    l_lines.append(f"1. HIGH VOLATILITY [Condition: {regime_text}]")
                    l_lines.append("-" * 60)
                    l_lines.append("[LONG ENTRY]")
                    l_lines.extend(["   • " + l for l in hv_long] if hv_long else ["   • No specific rules"])
                    l_lines.append("")
                    l_lines.append("[SHORT ENTRY]")
                    l_lines.extend(["   • " + l for l in hv_short] if hv_short else ["   • No specific rules"])
                    l_lines.append("")
                    l_lines.append(f"2. LOW VOLATILITY [Condition: Else]")
                    l_lines.append("-" * 60)
                    l_lines.append("[LONG ENTRY]")
                    l_lines.extend(["   • " + l for l in lv_long] if lv_long else ["   • No specific rules"])
                    l_lines.append("")
                    l_lines.append("[SHORT ENTRY]")
                    l_lines.extend(["   • " + l for l in lv_short] if lv_short else ["   • No specific rules"])
                    l_lines.append("")
                    l_lines.append("3. GENERAL TRAILING & REENTRY RULES")
                    l_lines.append("-" * 60)
                    l_lines.append("   • The main trailing i.e entire position trailed from the highest profit achieved in the trade after entry is 4 ATR")
                    l_lines.append("   • Reentry at 5 candle high/low and 20 candle high/low and another trailing for the entire position is 2.5 ATR from the respective")
                    
                    entry_logic_blob = "\n".join(l_lines)
                else:
                    entry_logic_blob = "Invalid Formula Structure"

            # --- 2. PROCESS GRID ---
            entry_grid_blob = "No Grid Data Provided"
            if entry['grid_text']:
                levels = process_grid_text(entry['grid_text'])
                if levels:
                    formatted_grid = format_grid_output(levels)
                    entry_grid_blob = (f"RISK MANAGEMENT GRID: {entry['product']} | {entry['asset']} | {entry['timeframe']}\n"
                                       + "="*60 + "\n\n" + formatted_grid)
                else:
                    entry_grid_blob = "Error Processing Grid Data (Check Format)"

            # --- 3. CONSOLIDATE TEXT OUTPUT ---
            full_text_output.append(entry_logic_blob)
            full_text_output.append("\n\n" + entry_grid_blob)
            full_text_output.append("\n" + "#"*60 + "\n")
            
            # --- 4. PPT SLIDES (2 per Entry) ---
            
            # Slide 1: Logic
            slide1 = prs.slides.add_slide(prs.slide_layouts[1])
            title1 = slide1.shapes.title
            title1.text = f"{entry['product']} | {entry['asset']} | {entry['timeframe']}"
            for p in title1.text_frame.paragraphs: p.font.name = 'Courier New'
            
            tf1 = slide1.placeholders[1].text_frame
            tf1.clear()
            tf1.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
            p1 = tf1.add_paragraph()
            p1.text = entry_logic_blob
            p1.font.name = 'Courier New'
            p1.font.size = Pt(10)

            # Slide 2: Grid Data (Blank Layout, Centered Box)
            slide2 = prs.slides.add_slide(prs.slide_layouts[6]) # 6 = Blank
            
            # Create a shape centered on the slide
            slide_w = prs.slide_width
            slide_h = prs.slide_height
            
            # Defined width/height (85% of slide)
            box_w = slide_w * 0.85
            box_h = slide_h * 0.85
            left = (slide_w - box_w) / 2
            top = (slide_h - box_h) / 2
            
            txBox = slide2.shapes.add_textbox(left, top, box_w, box_h)
            
            tf2 = txBox.text_frame
            tf2.clear()
            tf2.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
            # Center content vertically in the box
            tf2.vertical_anchor = MSO_ANCHOR.MIDDLE
            
            p2 = tf2.add_paragraph()
            p2.text = entry_grid_blob
            p2.font.name = 'Courier New'
            p2.font.size = Pt(10)
            # Text alignment remains LEFT by default

        if not processed_any:
            st.warning("No data entered.")
        else:
            final_text_str = "".join(full_text_output)
            st.markdown("### Generated Output")
            st.code(final_text_str, language="text")
            
            buf = io.BytesIO()
            prs.save(buf)
            buf.seek(0)
            
            st.sidebar.markdown("---")
            st.sidebar.download_button("📥 Download PowerPoint", buf, "Strategies_Breakdown.pptx", type="primary")

if __name__ == "__main__":
    main()