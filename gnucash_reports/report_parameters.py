
# ===============================================================================================
# report_parameters.py
# -----------------------------------------------------------------------------------------------
# Common parameters for report generation
# ===============================================================================================

# ===== Libraries ===============================================================================
from pathlib import Path
import argparse
from datetime import date
import pandas as pd

# Common functions libraries
from common_functions import excel_functions as xlsx
from common_functions import days_functions as fdays
from common_functions import config as cfg


def get_report_parameters(report_name, 
                          description, 
                          usage, 
                          output_format_default="html", 
                          target_date_default=None, 
                          max_level_default=2, 
                          all_branch_level1_default=False):
    """
    Function to set up and parse command-line arguments for the account report.
    Returns a dictionary with the parameters.
    """
    # target_date_default is resolved here (not in the function signature) because default
    # argument values are evaluated once, when the module is imported. Using date.today()
    # directly as a default would freeze "today" to the import time of this module instead
    # of the time this function is actually called.
    if target_date_default is None:
        target_date_default = date.today()

    # Set up argument parser
    parser = argparse.ArgumentParser(description=description, usage=usage)

    parser.add_argument("output_format", nargs="?", default=output_format_default,
                        choices=["html", "excel"],
                        help="Output format for the report (html/excel). Default: html")

    parser.add_argument("target_date", nargs="?", default=target_date_default,
                        type=fdays.parse_date,
                        help="Date (formats: dd/mm/yyyy, dd-mm-yyyy, yyyy-mm-dd)")

    parser.add_argument("max_level", nargs="?", default=max_level_default,
                        type=int,
                        help="Maximum level of accounts to display. Default: 2")
    
    def str2bool(v):
        return str(v).lower() in ("true", "1", "yes", "y")

    parser.add_argument("all_branch_level1", nargs="?", default=all_branch_level1_default,
                    type=str2bool,
                    help= """Filter accounts based on their type and the presence of relevant history.
                            An account is relevant if it has splits before the target date or if any of its descendants is relevant.

                            Parameter: all_branch_level1 (bool)
                            -----------------------------------------------------------------------
                            Controls whether the level-1 branch inclusion rule is applied.

                            Example account tree (actypes_to_include = ["MUTUAL", "BANK"]):
                                Investments  (ASSET)         <- level 1
                                    ├── FundA    (MUTUAL)    <- has splits  -> always relevant
                                    └── CashHold (ASSET)     <- no splits   -> actype NOT in actypes_to_include

                            all_branch_level1 = False (default):
                                Only accounts whose actype is in actypes_to_include AND that are
                                individually relevant are included.
                                Result: [Investments, FundA]   (CashHold excluded — wrong actype)

                            all_branch_level1 = True:
                                If at least one descendant of a level-1 account qualifies (actype in
                                actypes_to_include AND has relevant history), then ALL descendants of
                                that level-1 account are included regardless of their own actype.
                                Result: [Investments, FundA, CashHold]  (CashHold included even though
                                        its actype is ASSET, not in actypes_to_include)
                            -----------------------------------------------------------------------"""
                       )

    args = parser.parse_args()

    # Constants & runtime variables
    target_date   = args.target_date
    max_level     = args.max_level
    output_format = args.output_format
    all_branch_level1 = args.all_branch_level1
    
    file_date_prefix = target_date.strftime("%Y-%m-%d")

    # Load settings
    config = cfg.load_config()
    gnucash_book  = config.get("gnucash_file")
    reports_folder = config.get("reports_folder")
    report_folder = Path(reports_folder) if reports_folder else Path(__file__).parent / "reports"
    report_folder.mkdir(parents=True, exist_ok=True)  # Create the folder if it doesn't exist
    filename= report_folder / f"{file_date_prefix}_{report_name}"
    html_filename = f"{filename}.html"
    xlsx_filename = f"{filename}.xlsx"

    processing_report = True

    # Validation: check if path exists
    if not gnucash_book:
        print("Error: Parameter 'gnucash_file' not found in config.json")
        processing_report = False  
    elif not Path(gnucash_book).is_file(): 
        print(f"Error: Gnucash XML file not found at '{gnucash_book}'")
        processing_report = False  
    elif output_format == "excel":
        if xlsx.is_excel_file_locked(xlsx_filename):
            print("Excel file", xlsx_filename, "is open or locked. Process canceled.")
            processing_report = False
    
    rp = {
        "processing_report": processing_report,
        "output_format": output_format,
        "target_date": target_date,
        "max_level": max_level,
        "all_branch_level1": all_branch_level1,
        "gnucash_book": gnucash_book,
        "report_folder": report_folder,
        "html_filename": html_filename,
        "xlsx_filename": xlsx_filename
    }

    return rp

def get_excel_basic_formats(max_level):
    """
    Function to define and return basic Excel formats for the report.
    Returns a dictionary with the formats.
    """
    # Define basic formats
    text_fmt         = {'num_format': '@', 'align': 'left', 'valign': 'vcenter'}
    number_fmt       = {'num_format': '#,##0.00;[Red]-#,##0.00;"-"', 'align': 'right', 'valign': 'vcenter'}
    number_curr_fmt  = {'num_format': '#,##0.00;-#,##0.00;"-"', 'align': 'right', 'valign': 'vcenter'}
    currency_fmt     = {'num_format': '"$"#,##0.00;[Red]-"$"#,##0.00;"-"', 'align': 'right', 'valign': 'vcenter'}
    currency_usd_fmt = {'num_format': '"u$s "#,##0.00;[Red]-"u$s "#,##0.00;"-"', 'align': 'right', 'valign': 'vcenter'}
    percentage_fmt   = {'num_format': '0.0%;[Red]-0.0%;"-"', 'align': 'right', 'valign': 'vcenter'}

    title_fmt          = {'bold': True, 'font_name': 'Calibri', 'font_size': 10,
                          'align': 'center', 'valign': 'vcenter', 'bg_color': 'white'}
    title_currency_fmt = title_fmt | {"font_color": "#C00000"}
    title_account_fmt  = title_fmt | {"font_color": "#1F497D"}

    background_fmt = {'bg_color': '#FFFFFF', 'border': 0}
    separator_fmt  = {'bg_color': '#F2F2F2', 'border': 0}
    header_fmt     = {'bold': True, 'valign': 'vcenter', 'bg_color': '#404040', 'font_color': 'white', 'bottom': 1}

    acc_level_fmt = []
    acc_level_fmt.append({'bold': True, "font_color": "white", 'font_name': 'Calibri',
                          'font_size': 11, "bg_color": "#1F497D"})  # level 1

    if max_level > 2:
        acc_level_fmt.append({'bold': True, "font_color": "black", 'font_name': 'Calibri',
                               'font_size': 10, 'pattern': 0})  # level 2

    for _ in range(len(acc_level_fmt), max_level):
        acc_level_fmt.append({'bold': False, "font_color": "black", 'font_name': 'Calibri',
                               'font_size': 10, 'pattern': 0})  # level 2 or 3 and beyond
    formats = {
        "text": text_fmt,
        "number": number_fmt,
        "number_curr": number_curr_fmt,
        "currency": currency_fmt,
        "currency_usd": currency_usd_fmt,
        "percentage": percentage_fmt,
        "title_currency": title_currency_fmt,
        "title_account": title_account_fmt,
        "background": background_fmt,
        "separator": separator_fmt,
        "header": header_fmt,
        "account_levels": acc_level_fmt    
    }   

    return formats


# ===============================================================================================
# Shared HTML report helpers
# -------------------------------------------------------------------------------------------
# The following functions consolidate the code that was duplicated between
# accounts_report.py's and portfolio_report.py's export_data_to_html() functions:
# the CSS color palette, the Argentine-locale number/percentage formatters, and the
# small closures used to build styled <td> cells. Both reports keep their own layout
# logic (tables, headers, row grouping); only the low-level styling/formatting building
# blocks live here.
# ===============================================================================================

def get_html_colors():
    """
    Return the CSS color palette shared by all HTML reports (mirrors the xlsxwriter
    color choices used in the Excel exports, so HTML and Excel reports look consistent).
    """
    return {
        "title_bg":     "#404040",
        "title_fg":     "#FFFFFF",
        "separator":    "#F2F2F2",
        "background":   "#FFFFFF",
        "currency_bg":  "#C00000",
        "currency_hdr": "#C00000",
        "account_hdr":  "#1F497D",
        "level0_bg":    "#1F497D",
        "level0_fg":    "#FFFFFF",
        "levelx_fg":    "#000000",
        "negative":     "#C00000",
    }


def format_number_ar(value, prefix=""):
    """
    Format a number using Argentine locale conventions ('.' as thousands separator,
    ',' as decimal separator). Returns a tuple (text, is_negative).
    None/NaN values are rendered as '-' (needed by portfolio_report.py, where some
    metrics may be undefined for a given account/date).
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return "-", False

    negative = value < 0
    abs_val = abs(value)
    int_part = int(abs_val)
    dec_raw = round((abs_val - int_part) * 100)
    if dec_raw >= 100:
        int_part += 1
        dec_raw = 0
    int_str = f"{int_part:,}".replace(",", ".")
    text = f"{prefix}{int_str},{dec_raw:02d}"
    if negative:
        text = f"-{text}"
    return text, negative


def format_percent_ar(value):
    """
    Format a ratio (e.g. 0.05 -> '5,0%') using Argentine locale conventions.
    Returns a tuple (text, is_negative). None/NaN values are rendered as '-'.
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return "-", False

    pct = value * 100
    negative = pct < 0
    text = f"{abs(pct):.1f}%".replace(".", ",")
    if negative:
        text = f"-{text}"
    return text, negative


def get_html_cell_helpers(default_font_size=13, padding="3px 6px", sep_width="8px"):
    """
    Build the small HTML/CSS cell-generation closures shared by accounts_report.py and
    portfolio_report.py's export_data_to_html() functions, so each report doesn't
    reimplement the same <td> styling logic.

    `default_font_size`, `padding` and `sep_width` let each report keep its own visual
    density (accounts_report.py uses a larger font with tighter padding than
    portfolio_report.py). Parameter names match the ones used at the report call sites
    (e.g. `font_size=`) so both reports can keep calling the closures the same way they
    did before this code was moved here.

    Returns a dict with the following keys:
        "td"          - generic styled <td> cell builder
        "sep_td"      - thin separator <td> cell
        "number_td"   - <td> with an Argentine-locale formatted number (with optional
                         negative_color override, used when a negative value must stay
                         readable on a colored background, e.g. white on red)
        "percent_td"  - <td> with an Argentine-locale formatted percentage
        "cell_by_type"- <td> that picks number/percent formatting based on a
                         "currency" / "percentage" / "number" data_type string
        "header_td"   - centered, bold header <td>
        "colors"      - the color palette dict (see get_html_colors())
    """
    colors = get_html_colors()

    def _td(content, align, bg, fg, bold=False, font_size=default_font_size, is_negative=False):
        color = colors["negative"] if is_negative else fg
        styles = [
            f"background:{bg}", f"color:{color}", f"text-align:{align}",
            f"font-size:{font_size}px", "white-space:nowrap",
            f"padding:{padding}", "vertical-align:middle",
        ]
        if bold:
            styles.append("font-weight:bold")
        return f'<td style="{";".join(styles)}">{content}</td>'

    def _sep_td():
        return (f'<td style="background:{colors["separator"]}; width:{sep_width}; '
                f'min-width:{sep_width}; max-width:{sep_width}; padding:0;"></td>')

    def _number_td(value, prefix, bg, fg, bold=False, font_size=default_font_size, negative_color=None):
        text, negative = format_number_ar(value, prefix)
        effective_fg = negative_color if (negative_color and negative) else fg
        return _td(text, "right", bg, effective_fg, bold, font_size, is_negative=False)

    def _percent_td(value, bg, fg, bold=False, font_size=default_font_size):
        text, negative = format_percent_ar(value)
        return _td(text, "right", bg, fg, bold, font_size, is_negative=negative)

    def _cell_by_type(value, data_type, bg, fg, bold, font_size, prefix=""):
        if data_type == "currency":
            return _number_td(value, prefix, bg, fg, bold, font_size)
        elif data_type == "percentage":
            return _percent_td(value, bg, fg, bold, font_size)
        else:
            return _number_td(value, "", bg, fg, bold, font_size)

    def _header_td(content, fg, bg=None, font_size=13):
        bg = bg if bg is not None else colors["background"]
        return _td(content, "center", bg, fg, bold=True, font_size=font_size)

    return {
        "td": _td,
        "sep_td": _sep_td,
        "number_td": _number_td,
        "percent_td": _percent_td,
        "cell_by_type": _cell_by_type,
        "header_td": _header_td,
        "colors": colors,
    }