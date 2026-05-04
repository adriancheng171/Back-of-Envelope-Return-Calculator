import os
import sys
import re
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

COMP_FILE = "BOE_Comp_Sheet.xlsx"
CURRENT_YEAR = datetime.now().year

# Kelly Criterion parameters
KELLY_WIN_PROB = 0.55   # Assumed probability of achieving the BOE thesis
KELLY_MAX_LOSS = 30.0   # Assumed max drawdown % in a bear scenario

# ANSI color codes for Bloomberg terminal aesthetic
class C:
    AMBER = "\033[38;5;214m"
    GREEN = "\033[38;5;40m"
    RED = "\033[38;5;196m"
    WHITE = "\033[97m"
    GRAY = "\033[38;5;245m"
    BOLD = "\033[1m"
    DIM = "\033[2m"
    CYAN = "\033[38;5;81m"
    RESET = "\033[0m"

ANSI_RE = re.compile(r'\033\[[0-9;]*m')

def visible_len(s):
    return len(ANSI_RE.sub('', s))

def enable_ansi():
    if sys.platform == "win32":
        os.system("chcp 65001 >nul 2>&1")
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        try:
            import ctypes
            kernel32 = ctypes.windll.kernel32
            kernel32.SetConsoleMode(kernel32.GetStdHandle(-11), 7)
        except Exception:
            pass

# ── Layout helpers ──────────────────────────────────────────────

W = 70  # inner width

def box_top():
    print(f"{C.AMBER}+{'-' * (W + 2)}+{C.RESET}")

def box_bot():
    print(f"{C.AMBER}+{'-' * (W + 2)}+{C.RESET}")

def box_mid():
    print(f"{C.AMBER}+{'-' * (W + 2)}+{C.RESET}")

def box_row(text=""):
    vlen = visible_len(text)
    pad = W - vlen
    if pad < 0:
        pad = 0
    print(f"{C.AMBER}|{C.RESET} {text}{' ' * pad} {C.AMBER}|{C.RESET}")

def box_row_pair(left, right, col_w=33):
    lpad = col_w - visible_len(left)
    rpad = col_w - visible_len(right)
    if lpad < 0: lpad = 0
    if rpad < 0: rpad = 0
    mid_space = W - (col_w * 2) - 3
    if mid_space < 0: mid_space = 0
    line = f"{left}{' ' * lpad} {C.AMBER}|{C.RESET} {right}{' ' * rpad}{' ' * mid_space}"
    box_row(line)

def color_pct(val, force_sign=False):
    if val > 0:
        sign = "+" if force_sign else ""
        return f"{C.GREEN}{sign}{val:,.2f}%{C.RESET}"
    elif val < 0:
        return f"{C.RED}{val:,.2f}%{C.RESET}"
    else:
        return f"{C.GRAY}{val:,.2f}%{C.RESET}"

# ── Calculation functions ───────────────────────────────────────

def get_float_input(prompt):
    while True:
        try:
            return float(input(f"{C.AMBER}  > {C.WHITE}{prompt}{C.RESET}"))
        except ValueError:
            print(f"{C.RED}  Invalid input. Enter a number.{C.RESET}")

def get_yes_no_input(prompt):
    while True:
        choice = input(f"{C.AMBER}  > {C.WHITE}{prompt}{C.RESET}").strip()
        if choice in ('1', '0'):
            return int(choice)
        print(f"{C.RED}  Enter 1 or 0.{C.RESET}")

def calculate_adjusted_ebitda(ebitda, sbc, tax, mi):
    return ebitda - sbc - tax - mi

def calculate_gross_book_value(total_assets, accum_depr):
    return total_assets + accum_depr

def calculate_ratios(ebitda, adj_ebitda, ev, gbv, tax):
    cap = (ebitda / ev) * 100 if ev != 0 else 0
    adj_cap = (adj_ebitda / ev) * 100 if ev != 0 else 0
    yoc = (ebitda / gbv) * 100 if gbv != 0 else 0
    adj_yoc = (adj_ebitda / gbv) * 100 if gbv != 0 else 0
    tax_rate = (tax / ebitda) * 100 if ebitda != 0 else 0
    return cap, adj_cap, yoc, adj_yoc, tax_rate

def calculate_capex_to_ebitda(capex, adj_ebitda):
    if adj_ebitda <= 0:
        return 0
    return (capex / adj_ebitda) * 100

def calculate_organic_growth(past_ebitda, current_ebitda, capex_values, adj_yoc, years):
    sum_capex = sum(capex_values)
    ebitda_reinv = sum_capex * (adj_yoc / 100)
    expected = past_ebitda + ebitda_reinv
    if expected <= 0:
        return 0, sum_capex, ebitda_reinv
    ratio = current_ebitda / expected
    if ratio <= 0:
        return 0, sum_capex, ebitda_reinv
    og = (ratio ** (1 / years) - 1) * 100
    return og, sum_capex, ebitda_reinv

def calculate_blended_shortcut(cx_ebitda, adj_yoc, adj_cap):
    return ((cx_ebitda / 100) * adj_yoc) + ((1 - (cx_ebitda / 100)) * adj_cap)

def calculate_rfcr(term_cap, adj_yoc, adj_cap, capex, ev):
    if term_cap <= 0 or ev <= 0 or adj_yoc == 0:
        return 0, 0, 0, 0, 0
    vc = (adj_yoc / term_cap) - 1
    cx_ev = (capex / ev) * 100
    r = cx_ev / 100
    drag = -(r * adj_cap)
    boost = r * vc * 100
    rfcr = (r * vc * 100) + ((1 - r) * adj_cap)
    return vc, cx_ev, rfcr, drag, boost

# ── Bloomberg-style display ─────────────────────────────────────

def print_bb_waterfall(label, ticker, ebitda_val, ev_val, cap_rate, sbc_pct, tax_pct, mi_pct,
                       adj_cap, cx_drag, reinv_boost, rfcr, og, total_return, supp, period=""):

    box_top()

    # Title bar
    left_title = f"{C.AMBER}{C.BOLD}{ticker} US EQUITY{C.RESET}"
    right_title = f"{C.CYAN}{label}{C.RESET}"
    if period:
        right_title += f" {C.GRAY}({period}){C.RESET}"
    gap = W - visible_len(left_title) - visible_len(right_title)
    if gap < 1: gap = 1
    box_row(f"{left_title}{' ' * gap}{right_title}")

    box_mid()

    # Key figures - two columns
    ev_ebitda = ev_val / ebitda_val if ebitda_val != 0 else 0
    fcf = supp.get("fcf_yield", 0)

    l1 = f"{C.GRAY}EBITDA{C.RESET}          {C.WHITE}{ebitda_val:>16,.0f}{C.RESET}"
    r1 = f"{C.GRAY}EV/EBITDA{C.RESET}    {C.WHITE}{ev_ebitda:>8,.1f}x{C.RESET}"
    box_row_pair(l1, r1)

    l2 = f"{C.GRAY}Enterprise Val{C.RESET}  {C.WHITE}{ev_val:>16,.0f}{C.RESET}"
    r2 = f"{C.GRAY}FCF Yield{C.RESET}    {C.WHITE}{fcf:>8,.2f}%{C.RESET}"
    box_row_pair(l2, r2)

    box_row("")

    # Supplementary metrics
    box_mid()
    box_row(f"  {C.AMBER}{C.BOLD}SUPPLEMENTARY METRICS{C.RESET}")
    box_mid()

    items = supp.get("items", {})
    keys = list(items.keys())
    mid = (len(keys) + 1) // 2
    lk = keys[:mid]
    rk = keys[mid:]

    for i in range(max(len(lk), len(rk))):
        left = ""
        right = ""
        if i < len(lk):
            left = f"{C.GRAY}{lk[i]:<22}{C.RESET} {C.WHITE}{items[lk[i]]:>9}{C.RESET}"
        if i < len(rk):
            right = f"{C.GRAY}{rk[i]:<22}{C.RESET} {C.WHITE}{items[rk[i]]:>9}{C.RESET}"
        box_row_pair(left, right)

    # Waterfall
    box_mid()
    box_row(f"  {C.AMBER}{C.BOLD}TOTAL RETURN WATERFALL{C.RESET}")
    box_mid()
    box_row("")

    def wf(desc, val, indent=False):
        pfx = "    " if indent else "  "
        cv = color_pct(val, force_sign=indent)
        label_text = f"{pfx}{C.WHITE}{desc}{C.RESET}"
        gap = W - visible_len(label_text) - visible_len(cv) - 2
        if gap < 1: gap = 1
        box_row(f"{label_text}{' ' * gap}{cv}")

    def wf_sep(char="-"):
        box_row(f"{'':>44}{C.AMBER}{char * 20}{C.RESET}")

    wf("Cap Rate (EBITDA / EV)", cap_rate)
    wf("(-) SBC / EV", sbc_pct, indent=True)
    wf("(-) Tax / EV", tax_pct, indent=True)
    wf("(-) Minority Interest / EV", mi_pct, indent=True)
    wf_sep()
    wf("= Adjusted Cap Rate", adj_cap)
    wf("(-) CapEx Drag on Base Yield", cx_drag, indent=True)
    wf("(+) Reinvestment Value Creation", reinv_boost, indent=True)
    wf_sep()
    wf("= Reinvestment Factored Cap Rate", rfcr)
    wf("(+) Organic Growth", og, indent=True)
    wf_sep("=")
    box_row("")

    # Verdict
    if total_return > 15:
        tc, v = C.GREEN, "HOME RUN"
    elif total_return > 10:
        tc, v = C.CYAN, "SOLID COMPOUNDER"
    elif total_return > 7:
        tc, v = C.AMBER, "DECENT"
    else:
        tc, v = C.RED, "PASS"

    tr_text = f"  {C.BOLD}{tc}>>> TOTAL RETURN:  {total_return:,.2f}%   [{v}]{C.RESET}"
    box_row(tr_text)
    box_row("")
    box_bot()


# ── Input save / load ──────────────────────────────────────────

INPUT_HEADER = "--- RAW INPUTS ---"
INPUT_FOOTER = "--- END INPUTS ---"

def save_inputs_block(ticker, ev, ebitda, sbc, tax, mi, ta, ad, capex,
                      calc_organic, analysis_years, past_ebitda, capex_values,
                      has_forward, forward_ebitda, forward_period, terminal_cap_rate):
    lines = [INPUT_HEADER]
    lines.append(f"ticker={ticker}")
    lines.append(f"ev={ev}")
    lines.append(f"ebitda={ebitda}")
    lines.append(f"sbc={sbc}")
    lines.append(f"tax={tax}")
    lines.append(f"mi={mi}")
    lines.append(f"total_assets={ta}")
    lines.append(f"accum_depr={ad}")
    lines.append(f"capex={capex}")
    lines.append(f"calc_organic={calc_organic}")
    lines.append(f"analysis_years={analysis_years}")
    lines.append(f"past_ebitda={past_ebitda}")
    lines.append(f"capex_values={','.join(str(v) for v in capex_values)}")
    lines.append(f"has_forward={has_forward}")
    lines.append(f"forward_ebitda={forward_ebitda if forward_ebitda is not None else ''}")
    lines.append(f"forward_period={forward_period}")
    lines.append(f"terminal_cap_rate={terminal_cap_rate}")
    lines.append(INPUT_FOOTER)
    return "\n".join(lines)

def load_inputs(ticker):
    filepath = f"{ticker}.txt"
    if not os.path.exists(filepath):
        return None
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            content = f.read()
        if INPUT_HEADER not in content:
            return None
        block = content.split(INPUT_HEADER)[1].split(INPUT_FOOTER)[0]
        d = {}
        for line in block.strip().split("\n"):
            if "=" in line:
                k, v = line.split("=", 1)
                d[k.strip()] = v.strip()
        result = {
            "ev": float(d.get("ev", 0)),
            "ebitda": float(d.get("ebitda", 0)),
            "sbc": float(d.get("sbc", 0)),
            "tax": float(d.get("tax", 0)),
            "mi": float(d.get("mi", 0)),
            "total_assets": float(d.get("total_assets", 0)),
            "accum_depr": float(d.get("accum_depr", 0)),
            "capex": float(d.get("capex", 0)),
            "calc_organic": int(d.get("calc_organic", 0)),
            "analysis_years": int(d.get("analysis_years", 1)),
            "past_ebitda": float(d.get("past_ebitda", 0)),
            "capex_values": [float(x) for x in d.get("capex_values", "").split(",") if x],
            "has_forward": int(d.get("has_forward", 0)),
            "forward_ebitda": float(d["forward_ebitda"]) if d.get("forward_ebitda") else None,
            "forward_period": d.get("forward_period", "N/A"),
            "terminal_cap_rate": float(d.get("terminal_cap_rate", 0)),
        }
        return result
    except Exception:
        return None


# ── Plain text output (for .txt file) ──────────────────────────

def format_txt(label, ticker, ebitda_val, ev_val, cap_rate, sbc_pct, tax_pct, mi_pct,
               adj_cap, cx_drag, reinv_boost, rfcr, og, total_return, supp, period=""):
    lines = []
    TW = 60
    title = f"{label}  >>  {ticker}"
    if period:
        title += f"  ({period})"

    lines.append("=" * TW)
    lines.append(title.center(TW))
    lines.append("=" * TW)
    lines.append(f"  EBITDA:              {ebitda_val:>18,.2f}")
    lines.append(f"  Enterprise Value:    {ev_val:>18,.2f}")
    lines.append("")

    items = supp.get("items", {})
    lines.append("  --- SUPPLEMENTARY METRICS ---".center(TW))
    for k, v in items.items():
        lines.append(f"    {k:<36} {v:>10}")
    lines.append("")
    lines.append("  " + "=" * (TW - 4))
    lines.append("  >>> TOTAL RETURN WATERFALL <<<".center(TW))
    lines.append("  " + "=" * (TW - 4))
    lines.append("")

    def row(desc, val, indent=False):
        pfx = "  " if indent else ""
        sign = "+" if val > 0 and indent else ("-" if val < 0 and indent else "")
        fmt = f"{sign}{abs(val):,.2f}%"
        lines.append(f"  {pfx}{desc:<36} {fmt:>14}")

    def sep(char="-"):
        lines.append(f"  {'':38} {char * 14}")

    row("Cap Rate (EBITDA / EV)", cap_rate)
    row("(-) SBC / EV", sbc_pct, indent=True)
    row("(-) Tax / EV", tax_pct, indent=True)
    row("(-) Minority Interest / EV", mi_pct, indent=True)
    sep()
    row("= Adjusted Cap Rate", adj_cap)
    row("(-) CapEx Drag on Base Yield", cx_drag, indent=True)
    row("(+) Reinvestment Value Creation", reinv_boost, indent=True)
    sep()
    row("= Reinvestment Factored Cap Rate", rfcr)
    row("(+) Organic Growth", og, indent=True)
    sep("=")
    lines.append("")

    if total_return > 15:    v = "HOME RUN"
    elif total_return > 10:  v = "SOLID COMPOUNDER"
    elif total_return > 7:   v = "DECENT"
    else:                    v = "PASS"
    lines.append(f"  >>> TOTAL RETURN:  {total_return:,.2f}%  [{v}]".center(TW))
    lines.append("=" * TW)
    return "\n".join(lines)


# ── Comp spreadsheet ────────────────────────────────────────────

def calc_kelly(total_return):
    """Return (kelly_full_pct, kelly_half_pct) using module-level assumptions."""
    if total_return <= 0:
        return 0.0, 0.0
    p, L = KELLY_WIN_PROB, KELLY_MAX_LOSS
    num = p * total_return - (1 - p) * L
    den = total_return * (L / 100)
    full = max(0.0, (num / den) * 100) if den > 0 else 0.0
    return full, full / 2.0


def append_to_comp_sheet(ticker, data):
    headers = [
        "Ticker", "EV", "EBITDA", "EV/EBITDA",
        "Cap Rate %", "Adj Cap Rate %",
        "SBC/EV %", "Tax/EV %", "MI/EV %",
        "CapEx Drag %", "Reinv Value Creation %",
        "RFCR %", "Organic Growth %", "Total Return %",
        "YoC %", "Adj YoC %", "FCF Yield %",
        "CapEx/EV %", "CapEx/Adj EBITDA %",
        "Tax Rate %", "Terminal Cap %",
        "Blended Shortcut %", "Value Creation %",
        f"Kelly Full % (p={int(KELLY_WIN_PROB*100)}% L={int(KELLY_MAX_LOSS)}%)",
        "Kelly Half %",
    ]

    if os.path.exists(COMP_FILE):
        wb = load_workbook(COMP_FILE)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "BOE Comp"

        hfont = Font(bold=True, color="FFFFFF", size=11)
        hfill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
        halign = Alignment(horizontal="center", wrap_text=True)
        hborder = Border(bottom=Side(style="thin", color="2F5496"))

        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=h)
            cell.font = hfont
            cell.fill = hfill
            cell.alignment = halign
            cell.border = hborder

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{chr(64 + len(headers))}1"
        ws.column_dimensions["A"].width = 10
        for col in range(2, len(headers) + 1):
            letter = chr(64 + col) if col <= 26 else "A"
            ws.column_dimensions[letter].width = 14

    rn = ws.max_row + 1
    kelly_full, kelly_half = calc_kelly(data["total_return"])
    vals = [
        data["ticker"], data["ev"], data["ebitda"], data["ev_to_ebitda"],
        data["cap_rate"], data["adj_cap_rate"],
        data["sbc_pct"], data["tax_pct"], data["mi_pct"],
        data["capex_drag"], data["reinv_boost"],
        data["rfcr"], data["organic_growth"], data["total_return"],
        data["yoc"], data["adj_yoc"], data["fcf_yield"],
        data["capex_to_ev"], data["capex_to_ebitda"],
        data["tax_rate"], data["terminal_cap"],
        data["blended"], data["value_creation"],
        kelly_full, kelly_half,
    ]

    for col, val in enumerate(vals, 1):
        cell = ws.cell(row=rn, column=col, value=val)
        cell.font = Font(size=10)
        cell.alignment = Alignment(horizontal="right")
        if isinstance(val, float):
            if col in (2, 3):
                cell.number_format = '#,##0'
            elif col == 4:
                cell.number_format = '0.0"x"'
            else:
                cell.number_format = '0.00"%"'

    tr_cell = ws.cell(row=rn, column=14)
    tr = data["total_return"]
    if tr > 15:
        tr_cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        tr_cell.font = Font(bold=True, color="006100", size=10)
    elif tr > 10:
        tr_cell.fill = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
        tr_cell.font = Font(bold=True, color="2F5496", size=10)
    elif tr > 7:
        tr_cell.fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        tr_cell.font = Font(bold=True, color="BF8F00", size=10)
    else:
        tr_cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        tr_cell.font = Font(bold=True, color="9C0006", size=10)

    # Kelly columns: col 24 = Kelly Full, col 25 = Kelly Half
    for kelly_col in (24, 25):
        kc = ws.cell(row=rn, column=kelly_col)
        kv = kc.value or 0
        if kv > 20:
            kc.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
            kc.font = Font(bold=True, color="006100", size=10)
        elif kv > 10:
            kc.fill = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
            kc.font = Font(bold=True, color="2F5496", size=10)
        elif kv > 0:
            kc.fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
            kc.font = Font(bold=True, color="BF8F00", size=10)
        else:
            kc.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            kc.font = Font(bold=True, color="9C0006", size=10)

    wb.save(COMP_FILE)


# ── Main ────────────────────────────────────────────────────────

def evaluate_stock():
    enable_ansi()

    while True:
        HW = 58  # inner width of header box
        def hrow(text=""):
            vl = visible_len(text)
            print(f"  {C.AMBER}|{C.RESET} {text}{' ' * (HW - vl)} {C.AMBER}|{C.RESET}")
        print(f"\n{C.AMBER}  +{'-' * (HW + 2)}+")
        hrow()
        hrow(f"{C.AMBER}{C.BOLD}STOCK BOE SCREENER{C.RESET}               {C.GRAY}MANUAL ENTRY MODE{C.RESET}")
        hrow(f"{C.CYAN}Back of Envelope Capital Allocation Analyzer{C.RESET}")
        hrow(f"{C.GRAY}{datetime.now().strftime('%Y-%m-%d %H:%M')}{C.RESET}")
        hrow()
        print(f"  {C.AMBER}+{'-' * (HW + 2)}+{C.RESET}")
        print()

        ticker = input(f"{C.AMBER}  > {C.WHITE}Ticker: {C.RESET}").strip().upper()

        # Check for existing data
        prev = load_inputs(ticker)
        if prev:
            print(f"\n{C.GREEN}  Found existing data for {ticker} — loading previous inputs.{C.RESET}")
            enterprise_value = prev["ev"]
            ebitda = prev["ebitda"]
            stock_based_comp = prev["sbc"]
            income_tax = prev["tax"]
            minority_interest = prev["mi"]
            total_assets = prev["total_assets"]
            accumulated_depreciation = prev["accum_depr"]
            capex = prev["capex"]
            calc_organic = prev["calc_organic"]
            analysis_years = prev["analysis_years"]
            past_ebitda = prev["past_ebitda"]
            capex_values = prev["capex_values"]
            has_forward = prev["has_forward"]
            forward_ebitda = prev["forward_ebitda"]
            forward_period = prev["forward_period"]
            last_terminal_cap = prev["terminal_cap_rate"]
        else:
            last_terminal_cap = None

            print(f"\n{C.AMBER}  -- CORE FINANCIALS {'-' * 42}{C.RESET}")
            enterprise_value = get_float_input("Enterprise Value (EV): ")
            ebitda = get_float_input("EBITDA: ")
            stock_based_comp = get_float_input("Stock-Based Compensation: ")
            income_tax = get_float_input("Income Tax: ")
            minority_interest = get_float_input("Minority Interest: ")
            total_assets = get_float_input("Total Assets: ")
            accumulated_depreciation = get_float_input("Accumulated Depreciation: ")
            capex = get_float_input("CapEx (current year): ")

            print(f"\n{C.AMBER}  -- ORGANIC GROWTH {'-' * 43}{C.RESET}")
            calc_organic = get_yes_no_input("Calculate organic growth? (1=Yes 0=No): ")

            capex_values = []
            past_ebitda = ebitda
            analysis_years = 1
            if calc_organic == 1:
                analysis_years = int(get_float_input("Lookback years: "))
                past_ebitda = get_float_input(f"EBITDA from {analysis_years} years ago: ")
                for i in range(analysis_years, 0, -1):
                    yr = CURRENT_YEAR - i
                    cx = get_float_input(f"CapEx {yr}: ")
                    capex_values.append(cx)

            print(f"\n{C.AMBER}  -- FORWARD ESTIMATE {'-' * 41}{C.RESET}")
            has_forward = get_yes_no_input("Enter forward EBITDA estimate? (1=Yes 0=No): ")
            forward_ebitda = None
            forward_period = "N/A"
            if has_forward == 1:
                forward_ebitda = get_float_input("Forward EBITDA: ")
                forward_period = input(f"{C.AMBER}  > {C.WHITE}Forward period (e.g. 2027): {C.RESET}").strip()

        # ── Review & Edit loop ─────────────────────────────────────
        while True:
            fields = [
                ("Ticker", ticker, "str"),
                ("Enterprise Value (EV)", enterprise_value, "float"),
                ("EBITDA", ebitda, "float"),
                ("Stock-Based Compensation", stock_based_comp, "float"),
                ("Income Tax", income_tax, "float"),
                ("Minority Interest", minority_interest, "float"),
                ("Total Assets", total_assets, "float"),
                ("Accumulated Depreciation", accumulated_depreciation, "float"),
                ("CapEx (current year)", capex, "float"),
                ("Organic Growth?", "Yes" if calc_organic == 1 else "No", "toggle"),
            ]
            if calc_organic == 1:
                fields.append(("Lookback Years", analysis_years, "int"))
                fields.append(("Past EBITDA", past_ebitda, "float"))
                for idx, cx in enumerate(capex_values):
                    yr = CURRENT_YEAR - analysis_years + idx
                    fields.append((f"CapEx {yr}", cx, "float"))
            fields.append(("Forward Estimate?", "Yes" if has_forward == 1 else "No", "toggle"))
            if has_forward == 1:
                fields.append(("Forward EBITDA", forward_ebitda, "float"))
                fields.append(("Forward Period", forward_period, "str"))

            print(f"\n{C.AMBER}  +{'-' * 60}+{C.RESET}")
            print(f"{C.AMBER}  |{C.BOLD}  REVIEW INPUTS{C.RESET}{C.AMBER}{' ' * 45}|{C.RESET}")
            print(f"{C.AMBER}  +{'-' * 60}+{C.RESET}")
            for i, (name, val, _) in enumerate(fields, 1):
                if isinstance(val, float):
                    disp = f"{val:,.2f}"
                else:
                    disp = str(val)
                num = f"{C.CYAN}{i:>3}{C.RESET}"
                label = f"{C.GRAY}{name}{C.RESET}"
                print(f"  {num}  {label:<50} {C.WHITE}{disp}{C.RESET}")
            print(f"{C.AMBER}  +{'-' * 60}+{C.RESET}")
            choice = input(f"{C.AMBER}  > {C.WHITE}Enter # to edit, or press Enter to continue: {C.RESET}").strip()

            if choice == "":
                break

            try:
                ci = int(choice) - 1
                if ci < 0 or ci >= len(fields):
                    print(f"{C.RED}  Invalid number.{C.RESET}")
                    continue
            except ValueError:
                print(f"{C.RED}  Enter a number or press Enter.{C.RESET}")
                continue

            fname, _, ftype = fields[ci]

            if ftype == "str":
                new_val = input(f"{C.AMBER}  > {C.WHITE}{fname}: {C.RESET}").strip()
                if fname == "Ticker":
                    ticker = new_val.upper()
                elif fname == "Forward Period":
                    forward_period = new_val
            elif ftype == "float":
                new_val = get_float_input(f"{fname}: ")
                if fname == "Enterprise Value (EV)": enterprise_value = new_val
                elif fname == "EBITDA": ebitda = new_val
                elif fname == "Stock-Based Compensation": stock_based_comp = new_val
                elif fname == "Income Tax": income_tax = new_val
                elif fname == "Minority Interest": minority_interest = new_val
                elif fname == "Total Assets": total_assets = new_val
                elif fname == "Accumulated Depreciation": accumulated_depreciation = new_val
                elif fname == "CapEx (current year)": capex = new_val
                elif fname == "Past EBITDA": past_ebitda = new_val
                elif fname == "Forward EBITDA": forward_ebitda = new_val
                elif fname.startswith("CapEx "):
                    yr_str = fname.replace("CapEx ", "")
                    yr_num = int(yr_str)
                    cx_idx = yr_num - (CURRENT_YEAR - analysis_years)
                    if 0 <= cx_idx < len(capex_values):
                        capex_values[cx_idx] = new_val
            elif ftype == "int":
                new_val = int(get_float_input(f"{fname}: "))
                if fname == "Lookback Years":
                    old_years = analysis_years
                    analysis_years = new_val
                    if analysis_years != old_years:
                        capex_values = []
                        past_ebitda = get_float_input(f"EBITDA from {analysis_years} years ago: ")
                        for i in range(analysis_years, 0, -1):
                            yr = CURRENT_YEAR - i
                            cx = get_float_input(f"CapEx {yr}: ")
                            capex_values.append(cx)
            elif ftype == "toggle":
                if fname == "Organic Growth?":
                    calc_organic = 1 if calc_organic == 0 else 0
                    if calc_organic == 1:
                        analysis_years = int(get_float_input("Lookback years: "))
                        past_ebitda = get_float_input(f"EBITDA from {analysis_years} years ago: ")
                        capex_values = []
                        for i in range(analysis_years, 0, -1):
                            yr = CURRENT_YEAR - i
                            cx = get_float_input(f"CapEx {yr}: ")
                            capex_values.append(cx)
                    else:
                        capex_values = []
                        past_ebitda = ebitda
                        analysis_years = 1
                elif fname == "Forward Estimate?":
                    has_forward = 1 if has_forward == 0 else 0
                    if has_forward == 1:
                        forward_ebitda = get_float_input("Forward EBITDA: ")
                        forward_period = input(f"{C.AMBER}  > {C.WHITE}Forward period (e.g. 2027): {C.RESET}").strip()
                    else:
                        forward_ebitda = None
                        forward_period = "N/A"

        # Core calculations
        adj_ebitda = calculate_adjusted_ebitda(ebitda, stock_based_comp, income_tax, minority_interest)
        gbv = calculate_gross_book_value(total_assets, accumulated_depreciation)
        cap_rate, adj_cap, yoc, adj_yoc, tax_rate = calculate_ratios(
            ebitda, adj_ebitda, enterprise_value, gbv, income_tax)
        cx_ebitda = calculate_capex_to_ebitda(capex, adj_ebitda)
        blended = calculate_blended_shortcut(cx_ebitda, adj_yoc, adj_cap)

        organic_growth = 0.0
        if capex_values and analysis_years > 0:
            organic_growth, _, _ = calculate_organic_growth(
                past_ebitda, ebitda, capex_values, adj_yoc, analysis_years)

        ev = enterprise_value if enterprise_value != 0 else 1
        sbc_pct = -(stock_based_comp / ev) * 100
        tax_pct = -(income_tax / ev) * 100
        mi_pct = -(minority_interest / ev) * 100
        fcf_yield = ((adj_ebitda - capex) / ev) * 100
        ev_ebitda = enterprise_value / ebitda if ebitda != 0 else 0

        # Forward pre-calc
        fwd_cap = fwd_adj_cap = fwd_yoc = fwd_adj_yoc = fwd_tax_rate = 0
        fwd_sbc_pct = fwd_tax_pct = fwd_mi_pct = fwd_fcf = fwd_ev_ebitda = 0
        fwd_cx_ebitda = fwd_blended = 0
        if forward_ebitda:
            fwd_adj = calculate_adjusted_ebitda(forward_ebitda, stock_based_comp, income_tax, minority_interest)
            fwd_cap, fwd_adj_cap, fwd_yoc, fwd_adj_yoc, fwd_tax_rate = calculate_ratios(
                forward_ebitda, fwd_adj, enterprise_value, gbv, income_tax)
            fwd_cx_ebitda = calculate_capex_to_ebitda(capex, fwd_adj)
            fwd_blended = calculate_blended_shortcut(fwd_cx_ebitda, fwd_adj_yoc, fwd_adj_cap)
            fwd_sbc_pct = sbc_pct
            fwd_tax_pct = tax_pct
            fwd_mi_pct = mi_pct
            fwd_fcf = ((fwd_adj - capex) / ev) * 100
            fwd_ev_ebitda = enterprise_value / forward_ebitda if forward_ebitda != 0 else 0

        while True:
            print(f"\n{C.GRAY}  Terminal cap rate = market's implied yield on reinvested capital{C.RESET}")
            if last_terminal_cap:
                print(f"{C.GRAY}  Previous: {last_terminal_cap}%  (press Enter to reuse){C.RESET}")
                tc_input = input(f"{C.AMBER}  > {C.WHITE}Terminal Cap Rate (%): {C.RESET}").strip()
                if tc_input == "":
                    terminal_cap_rate = last_terminal_cap
                else:
                    terminal_cap_rate = float(tc_input)
            else:
                terminal_cap_rate = get_float_input("Terminal Cap Rate (%): ")
            last_terminal_cap = terminal_cap_rate

            vc, cx_ev, rfcr, cx_drag, reinv_boost = calculate_rfcr(
                terminal_cap_rate, adj_yoc, adj_cap, capex, enterprise_value)

            total_return = rfcr + organic_growth

            supp = {
                "fcf_yield": fcf_yield,
                "items": {
                    "Yield on Cost:": f"{yoc:,.2f}%",
                    "Adj. Yield on Cost:": f"{adj_yoc:,.2f}%",
                    "EV / EBITDA:": f"{ev_ebitda:,.1f}x",
                    "FCF Yield:": f"{fcf_yield:,.2f}%",
                    "CapEx / Adj EBITDA:": f"{cx_ebitda:,.2f}%",
                    "CapEx / EV:": f"{cx_ev:,.2f}%",
                    "Tax Rate:": f"{tax_rate:,.2f}%",
                    "Blended Shortcut:": f"{blended:,.2f}%",
                    f"Organic Growth ({analysis_years}yr):": f"{organic_growth:,.2f}%",
                    "Value Creation:": f"{vc * 100:,.2f}%",
                },
            }

            print_bb_waterfall("CURRENT YEAR", ticker, ebitda, enterprise_value,
                               cap_rate, sbc_pct, tax_pct, mi_pct,
                               adj_cap, cx_drag, reinv_boost, rfcr,
                               organic_growth, total_return, supp)

            fwd_txt = ""
            if forward_ebitda:
                fwd_vc, fwd_cx_ev, fwd_rfcr, fwd_drag, fwd_boost = calculate_rfcr(
                    terminal_cap_rate, fwd_adj_yoc, fwd_adj_cap, capex, enterprise_value)
                fwd_total = fwd_rfcr + organic_growth

                fwd_supp = {
                    "fcf_yield": fwd_fcf,
                    "items": {
                        "Yield on Cost:": f"{fwd_yoc:,.2f}%",
                        "Adj. Yield on Cost:": f"{fwd_adj_yoc:,.2f}%",
                        "EV / EBITDA:": f"{fwd_ev_ebitda:,.1f}x",
                        "FCF Yield:": f"{fwd_fcf:,.2f}%",
                        "CapEx / Adj EBITDA:": f"{fwd_cx_ebitda:,.2f}%",
                        "CapEx / EV:": f"{fwd_cx_ev:,.2f}%",
                        "Tax Rate:": f"{fwd_tax_rate:,.2f}%",
                        "Blended Shortcut:": f"{fwd_blended:,.2f}%",
                        f"Organic Growth ({analysis_years}yr):": f"{organic_growth:,.2f}%",
                        "Value Creation:": f"{fwd_vc * 100:,.2f}%",
                    },
                }

                print_bb_waterfall("FORWARD YEAR", ticker, forward_ebitda, enterprise_value,
                                   fwd_cap, fwd_sbc_pct, fwd_tax_pct, fwd_mi_pct,
                                   fwd_adj_cap, fwd_drag, fwd_boost, fwd_rfcr,
                                   organic_growth, fwd_total, fwd_supp, period=forward_period)

                fwd_txt = format_txt("FORWARD YEAR", ticker, forward_ebitda, enterprise_value,
                                     fwd_cap, fwd_sbc_pct, fwd_tax_pct, fwd_mi_pct,
                                     fwd_adj_cap, fwd_drag, fwd_boost, fwd_rfcr,
                                     organic_growth, fwd_total, fwd_supp, period=forward_period)

            # Export
            export = get_yes_no_input(f"Export to {ticker}.txt + comp sheet? (1=Yes 0=No): ")
            if export == 1:
                txt_out = format_txt("CURRENT YEAR", ticker, ebitda, enterprise_value,
                                     cap_rate, sbc_pct, tax_pct, mi_pct,
                                     adj_cap, cx_drag, reinv_boost, rfcr,
                                     organic_growth, total_return, supp)
                inputs_block = save_inputs_block(
                    ticker, enterprise_value, ebitda, stock_based_comp,
                    income_tax, minority_interest, total_assets,
                    accumulated_depreciation, capex, calc_organic,
                    analysis_years, past_ebitda, capex_values,
                    has_forward, forward_ebitda, forward_period,
                    terminal_cap_rate)
                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M")
                new_entry = f"[{timestamp}]\n{txt_out}\n"
                if fwd_txt:
                    new_entry += f"\n{fwd_txt}\n"

                existing = ""
                filepath = f"{ticker}.txt"
                if os.path.exists(filepath):
                    with open(filepath, 'r', encoding='utf-8') as f:
                        existing = f.read()
                    if INPUT_HEADER in existing:
                        existing = existing.split(INPUT_HEADER)[0].rstrip()
                    if existing:
                        existing += "\n\n"

                with open(filepath, 'w', encoding='utf-8') as f:
                    f.write(existing + new_entry + "\n\n" + inputs_block + "\n")
                print(f"\n{C.GREEN}  Saved to {ticker}.txt{C.RESET}")

                comp_data = {
                    "ticker": ticker, "ev": enterprise_value, "ebitda": ebitda,
                    "ev_to_ebitda": ev_ebitda, "cap_rate": cap_rate, "adj_cap_rate": adj_cap,
                    "sbc_pct": sbc_pct, "tax_pct": tax_pct, "mi_pct": mi_pct,
                    "capex_drag": cx_drag, "reinv_boost": reinv_boost,
                    "rfcr": rfcr, "organic_growth": organic_growth, "total_return": total_return,
                    "yoc": yoc, "adj_yoc": adj_yoc, "fcf_yield": fcf_yield,
                    "capex_to_ev": cx_ev, "capex_to_ebitda": cx_ebitda,
                    "tax_rate": tax_rate, "terminal_cap": terminal_cap_rate,
                    "blended": blended, "value_creation": vc * 100,
                }
                append_to_comp_sheet(ticker, comp_data)
                print(f"{C.GREEN}  Appended to {COMP_FILE}{C.RESET}")

            try_again = get_yes_no_input("Try another terminal cap rate? (1=Yes 0=No): ")
            if try_again == 0:
                break

        run_again = get_yes_no_input("Evaluate another stock? (1=Yes 0=No): ")
        if run_again == 0:
            print(f"\n{C.AMBER}  -- Session ended. Happy hunting. --{C.RESET}\n")
            break

if __name__ == "__main__":
    evaluate_stock()
