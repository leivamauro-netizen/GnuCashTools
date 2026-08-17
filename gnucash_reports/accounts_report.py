# ===============================================================================================
# accounts_report.py
# -----------------------------------------------------------------------------------------------
# Create report of asset and liability accounts from GnuCash
# ===============================================================================================

PROGRAM_VERSION = "V1.1 - 2026-04-26"

# ===== Bootstrap: allow running this file directly ==============================================
# If launched as `python accounts_report.py` (or VS Code's "Run Python File" button) instead of
# `python -m gnucash_reports.accounts_report` or the installed `gnucash-accounts-report` command,
# Python only adds this file's own folder to sys.path, not the project root — so the
# `common_functions` / `gnucashxml` imports below would fail. This adds the project root so it
# works either way, without requiring the package to be installed first.
if __name__ == "__main__" and __package__ is None:
    import sys
    from pathlib import Path as _Path
    sys.path.insert(0, str(_Path(__file__).resolve().parent.parent))

# ===== Libraries ===============================================================================
from pathlib import Path
import pandas as pd
from datetime import timedelta

# Common functions libraries
from common_functions import excel_functions as xlsx
from gnucash_reports import report_parameters as rp

# Excel and web libraries
import xlsxwriter
import webbrowser

# GnuCash library
from gnucashxml import account_position

# ==== FUNCTIONS ================================================================================

def export_data_to_excel(xlsx_filename, hist_acc_metrics, hist_cur_metrics,
                               target_dates, date_suffix_labels, max_level, blocks, block_cols):
    """Generate an Excel report using xlsxwriter."""

    writer = pd.ExcelWriter(xlsx_filename, engine='xlsxwriter')
    workbook = writer.book
    worksheet = workbook.add_worksheet('Summary')

    # Get custom basic formats
    b_ftms = rp.get_excel_basic_formats(max_level)
    
    text_fmt         = b_ftms["text"]
    number_curr_fmt  = b_ftms["number_curr"]
    number_fmt       = b_ftms["number"]
    currency_fmt     = b_ftms["currency"]
    currency_usd_fmt = b_ftms["currency_usd"]
    percentage_fmt   = b_ftms["percentage"]

    title_currency_fmt = b_ftms["title_currency"]
    title_account_fmt  = b_ftms["title_account"]

    w_background_fmt = workbook.add_format(b_ftms["background"])
    w_separator_fmt  = workbook.add_format(b_ftms["separator"])
    w_header_fmt     = workbook.add_format(b_ftms["header"])

    acc_level_fmt = b_ftms["account_levels"]

    # Apply column sizes and basic background formats
    for c in range(block_cols):
        if c == 0:
            worksheet.set_column(c, c, 40)                      # Account name
        elif c == 1:
            worksheet.set_column(c, c, 17)                      # Market Value
        elif c == 2:
            worksheet.set_column(c, c, 8)                       # Percentage of Parent
        elif c == 3:
            worksheet.set_column(c, c, 1, w_separator_fmt)      # Column separator
        else:
            sb = c % 4
            if sb == 0:   worksheet.set_column(c, c, 17)        # Market Value xTD
            elif sb == 1: worksheet.set_column(c, c, 8)         # Percentage of Parent xTD
            elif sb == 2: worksheet.set_column(c, c, 17)        # Diff vs reference date
            elif sb == 3: worksheet.set_column(c, c, 1, w_separator_fmt)  # Separator

    for c in range(block_cols, block_cols + 10):
        worksheet.set_column(c, c, 10, w_background_fmt)

    # Report Header
    worksheet.set_row(0, 20, w_header_fmt)
    worksheet.write(0, 0, "  ACCOUNTS SUMMARY REPORT - {}".format(target_dates[0].strftime('%d/%m/%Y')),
                    w_header_fmt)

    # Currencies section: titles
    titles = ["Currency", target_dates[0].strftime("%d/%m/%Y"), " ", " ",
              "BoM Balance", " ", "Diff MTD", " ",
              "BoY Balance", " ", "Diff YTD", " "]
    for b in range(3, blocks):
        titles.append(target_dates[b].strftime("%d/%m/%Y"))
        titles.append(" ")
        titles.append(target_dates[b].strftime("%d/%m") + " vs " + target_dates[0].strftime("%d/%m"))
        titles.append(" ")
    w_title_currency_fmt = workbook.add_format(title_currency_fmt)
    worksheet.write_row(1, 0, titles, w_title_currency_fmt)

    # Currencies totals values
    sheet_row = 2
    w_text_fmt   = workbook.add_format(acc_level_fmt[0] | text_fmt   | {"bg_color": "#C00000"})
    w_number_fmt = workbook.add_format(acc_level_fmt[0] | number_curr_fmt | {"bg_color": "#C00000"})

    for cur in hist_cur_metrics.itertuples(index=False):
        for b in range(blocks):
            total_value = getattr(cur, f"market_value_{date_suffix_labels[b]}")
            if b == 0:
                ref_value = total_value
                worksheet.write(sheet_row, 0, "  " + cur.currency, w_text_fmt)
                worksheet.write(sheet_row, 1, total_value, w_number_fmt)
                worksheet.write(sheet_row, 2, " ", w_text_fmt)
            else:
                start_col = 4 * b
                worksheet.write(sheet_row, start_col,     total_value,             w_number_fmt)
                worksheet.write(sheet_row, start_col + 1, "  ",                    w_text_fmt)
                worksheet.write(sheet_row, start_col + 2, ref_value - total_value, w_number_fmt)
            worksheet.write(sheet_row, 2, " ", w_text_fmt)
        sheet_row += 1

    # Separator between currencies and accounts
    for i in range(blocks * 4 + 10):
        worksheet.write(sheet_row, i, " ", w_background_fmt)
    sheet_row += 1

    # Accounts section: titles
    titles = ["Account", target_dates[0].strftime("%d/%m/%Y"), "% Parent", " ",
              "BoM Balance", "% Parent", "Diff MTD", " ",
              "BoY Balance", "% Parent", "Diff YTD", " "]
    for b in range(3, blocks):
        titles.append(target_dates[b].strftime("%d/%m/%Y"))
        titles.append("% Parent")
        titles.append(target_dates[b].strftime("%d/%m") + " vs " + target_dates[0].strftime("%d/%m"))
        titles.append(" ")
    w_title_account_fmt = workbook.add_format(title_account_fmt)
    worksheet.write_row(sheet_row, 0, titles, w_title_account_fmt)

    # Accounts totals formats
    w_acc_text_fmt         = []
    w_acc_currency_fmt     = []
    w_acc_currency_usd_fmt = []
    w_acc_percentage_fmt   = []
    for i in range(len(acc_level_fmt)):
        w_acc_text_fmt.append(workbook.add_format(acc_level_fmt[i] | text_fmt))
        w_acc_currency_fmt.append(workbook.add_format(acc_level_fmt[i] | currency_fmt))
        w_acc_currency_usd_fmt.append(workbook.add_format(acc_level_fmt[i] | currency_usd_fmt))
        w_acc_percentage_fmt.append(workbook.add_format(acc_level_fmt[i] | percentage_fmt))

    # Accounts totals values
    sheet_row += 1
    last_account_l1 = None

    for acc in hist_acc_metrics.itertuples(index=False):
        lvl = acc.level - 1
        currency = acc.currency

        if lvl > (max_level - 1):
            continue

        if lvl == 0:
            current_account_l1 = acc.account_name
            if last_account_l1 is not None and current_account_l1 != last_account_l1:
                worksheet.set_row(sheet_row, 5)
                worksheet.write_row(sheet_row, 0, [" "] * block_cols, w_separator_fmt)
                sheet_row += 1
            last_account_l1 = current_account_l1

        curr_fmt = w_acc_currency_usd_fmt[lvl] if currency == "USD" else w_acc_currency_fmt[lvl]

        for b in range(blocks):
            total_value = getattr(acc, f"market_value_{date_suffix_labels[b]}")
            percentage = (getattr(acc, f"share_of_commodity_pct_{date_suffix_labels[b]}") if lvl == 0
                          else getattr(acc, f"share_of_parent_pct_{date_suffix_labels[b]}"))

            if b == 0:
                ref_value = total_value
                worksheet.write(sheet_row, 0, " " + "     " * lvl + acc.account_name, w_acc_text_fmt[lvl])
                worksheet.write(sheet_row, 1, total_value, curr_fmt)
                worksheet.write(sheet_row, 2, percentage, w_acc_percentage_fmt[lvl])
            else:
                start_col = 4 * b
                worksheet.write(sheet_row, start_col,     total_value,             curr_fmt)
                worksheet.write(sheet_row, start_col + 1, percentage,              w_acc_percentage_fmt[lvl])
                worksheet.write(sheet_row, start_col + 2, ref_value - total_value, curr_fmt)

        sheet_row += 1

    writer.close()


def export_data_to_html(html_filename, hist_acc_metrics, hist_cur_metrics,
                              target_dates, date_suffix_labels, max_level, blocks, block_cols):
    """Generate an HTML report matching the Excel layout."""

    # -- Shared HTML colors, number/percent formatting and <td> cell builders --
    # (moved to report_parameters.py so accounts_report.py and portfolio_report.py
    # don't each reimplement the same HTML styling/formatting logic)
    html_colors = rp.get_html_colors()
    COLOR_TITLE_BG      = html_colors["title_bg"]
    COLOR_TITLE_FG      = html_colors["title_fg"]
    COLOR_SEPARATOR     = html_colors["separator"]
    COLOR_BACKGROUND    = html_colors["background"]
    COLOR_CURRENCY_BG   = html_colors["currency_bg"]
    COLOR_CURRENCY_HDR  = html_colors["currency_hdr"]
    COLOR_ACCOUNT_HDR   = html_colors["account_hdr"]
    COLOR_LEVEL0_BG     = html_colors["level0_bg"]
    COLOR_LEVEL0_FG     = html_colors["level0_fg"]
    COLOR_LEVELX_FG     = html_colors["levelx_fg"]
    COLOR_NEGATIVE      = html_colors["negative"]

    cell_helpers = rp.get_html_cell_helpers(default_font_size=15, padding="2px 5px", sep_width="8px")
    _td         = cell_helpers["td"]
    _sep_td     = cell_helpers["sep_td"]
    _number_td  = cell_helpers["number_td"]
    _percent_td = cell_helpers["percent_td"]
    _header_td  = cell_helpers["header_td"]

    # -- Column widths (mirrors worksheet.set_column calls) --------------------
    COL_W_ACCOUNT = "220px"
    COL_W_VALUE   = "130px"
    COL_W_PCT     =  "70px"
    COL_W_DIFF    = "130px"
    COL_W_SEP     =  "10px"

    def _build_colgroup():
        cols = [f'<col style="width:{COL_W_ACCOUNT}">']
        for b in range(blocks):
            cols.append(f'<col style="width:{COL_W_VALUE}">')
            cols.append(f'<col style="width:{COL_W_PCT}">')
            if b == 0:
                cols.append(f'<col style="width:{COL_W_SEP}">')
            else:
                cols.append(f'<col style="width:{COL_W_DIFF}">')
            cols.append(f'<col style="width:{COL_W_SEP}">')
        return "<colgroup>" + "".join(cols) + "</colgroup>"

    def _build_report_header(target_date):
        total_cols = block_cols + 1
        style = (
            f"background:{COLOR_TITLE_BG};"
            f"color:{COLOR_TITLE_FG};"
            "font-weight:bold;"
            "font-size:14pt;"
            "padding:5px 5px;"
            "vertical-align:middle"
        )
        label = f"&nbsp;&nbsp;ACCOUNTS SUMMARY REPORT - {target_date.strftime('%d/%m/%Y')}"
        return f'<tr><td colspan="{total_cols}" style="{style}">{label}</td></tr>\n'

    def _build_currency_header_row():
        cells = [_header_td("Currency", COLOR_CURRENCY_HDR)]
        cells.append(_header_td(target_dates[0].strftime("%d/%m/%Y"), COLOR_CURRENCY_HDR))
        cells.append(_header_td("", COLOR_CURRENCY_HDR))
        cells.append(_header_td("", COLOR_CURRENCY_HDR))
        cells.append(_sep_td())
        cells.append(_header_td("BoM Balance", COLOR_CURRENCY_HDR))
        cells.append(_header_td("", COLOR_CURRENCY_HDR))
        cells.append(_header_td("Diff MTD", COLOR_CURRENCY_HDR))
        cells.append(_sep_td())
        cells.append(_header_td("BoY Balance", COLOR_CURRENCY_HDR))
        cells.append(_header_td("", COLOR_CURRENCY_HDR))
        cells.append(_header_td("Diff YTD", COLOR_CURRENCY_HDR))
        cells.append(_sep_td())
        for b in range(3, blocks):
            cells.append(_header_td(target_dates[b].strftime("%d/%m/%Y"), COLOR_CURRENCY_HDR))
            cells.append(_header_td("", COLOR_CURRENCY_HDR))
            label = target_dates[b].strftime("%d/%m") + " vs " + target_dates[0].strftime("%d/%m")
            cells.append(_header_td(label, COLOR_CURRENCY_HDR))
            cells.append(_sep_td())
        return f'<tr>{"".join(cells)}</tr>\n'

    def _build_currency_data_rows():
        rows_html = ""
        for cur in hist_cur_metrics.itertuples(index=False):
            data_cells = []
            ref_value = None
            for b in range(blocks):
                total_value = getattr(cur, f"market_value_{date_suffix_labels[b]}")
                if b == 0:
                    ref_value = total_value
                    data_cells.append(_number_td(total_value, "", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG,
                                                 bold=True, font_size=15, negative_color=COLOR_LEVEL0_FG))
                    data_cells.append(_td("", "left", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=15))
                    data_cells.append(_td("", "left", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=15))
                    data_cells.append(_sep_td())
                else:
                    data_cells.append(_number_td(total_value, "", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG,
                                                 bold=True, font_size=15, negative_color=COLOR_LEVEL0_FG))
                    data_cells.append(_td("", "left", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=15))
                    diff = ref_value - total_value
                    data_cells.append(_number_td(diff, "", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG,
                                                 bold=True, font_size=15, negative_color=COLOR_LEVEL0_FG))
                    data_cells.append(_sep_td())
            label_cell = _td(f"&nbsp;&nbsp;{cur.currency}", "left",
                             COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=15)
            rows_html += f'<tr>{label_cell}{"".join(data_cells)}</tr>\n'
        return rows_html

    def _build_blank_separator_row():
        total_cols = block_cols + 1
        style = f"background:{COLOR_BACKGROUND};height:6px"
        return f'<tr><td colspan="{total_cols}" style="{style}"></td></tr>\n'

    def _build_account_header_row():
        cells = [_header_td("Account", COLOR_ACCOUNT_HDR)]
        cells.append(_header_td(target_dates[0].strftime("%d/%m/%Y"), COLOR_ACCOUNT_HDR))
        cells.append(_header_td("% Parent", COLOR_ACCOUNT_HDR))
        cells.append(_header_td("", COLOR_ACCOUNT_HDR))
        cells.append(_sep_td())
        cells.append(_header_td("BoM Balance", COLOR_ACCOUNT_HDR))
        cells.append(_header_td("% Parent", COLOR_ACCOUNT_HDR))
        cells.append(_header_td("Diff MTD", COLOR_ACCOUNT_HDR))
        cells.append(_sep_td())
        cells.append(_header_td("BoY Balance", COLOR_ACCOUNT_HDR))
        cells.append(_header_td("% Parent", COLOR_ACCOUNT_HDR))
        cells.append(_header_td("Diff YTD", COLOR_ACCOUNT_HDR))
        cells.append(_sep_td())
        for b in range(3, blocks):
            cells.append(_header_td(target_dates[b].strftime("%d/%m/%Y"), COLOR_ACCOUNT_HDR))
            cells.append(_header_td("% Parent", COLOR_ACCOUNT_HDR))
            label = target_dates[b].strftime("%d/%m") + " vs " + target_dates[0].strftime("%d/%m")
            cells.append(_header_td(label, COLOR_ACCOUNT_HDR))
            cells.append(_sep_td())
        return f'<tr>{"".join(cells)}</tr>\n'

    def _build_group_separator_row():
        total_cols = block_cols + 1
        style = f"background:{COLOR_SEPARATOR};height:4px"
        return f'<tr><td colspan="{total_cols}" style="{style}"></td></tr>\n'

    def _build_account_data_rows():
        rows_html = ""
        last_account_l1 = None

        for acc in hist_acc_metrics.itertuples(index=False):
            lvl = acc.level - 1
            currency = acc.currency

            if lvl > (max_level - 1):
                continue

            if lvl == 0:
                current_account_l1 = acc.account_name
                if last_account_l1 is not None and current_account_l1 != last_account_l1:
                    rows_html += _build_group_separator_row()
                last_account_l1 = current_account_l1

            if lvl == 0:
                bg, fg, bold, font_size = COLOR_LEVEL0_BG, COLOR_LEVEL0_FG, True, 15
            else:
                bg, fg, bold, font_size = COLOR_BACKGROUND, COLOR_LEVELX_FG, False, 13.5

            prefix = "u$s " if currency == "USD" else "$"
            indent = "&nbsp;" + "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" * lvl
            name_cell = _td(indent + acc.account_name, "left", bg, fg, bold, font_size)

            data_cells = []
            ref_value = None

            for b in range(blocks):
                total_value = getattr(acc, f"market_value_{date_suffix_labels[b]}")
                percentage = (getattr(acc, f"share_of_commodity_pct_{date_suffix_labels[b]}") if lvl == 0
                              else getattr(acc, f"share_of_parent_pct_{date_suffix_labels[b]}"))

                if b == 0:
                    ref_value = total_value
                    data_cells.append(_number_td(total_value, prefix, bg, fg, bold, font_size))
                    data_cells.append(_percent_td(percentage, bg, fg, bold, font_size))
                    data_cells.append(_td("", "left", bg, fg, bold, font_size))
                    data_cells.append(_sep_td())
                else:
                    data_cells.append(_number_td(total_value, prefix, bg, fg, bold, font_size))
                    data_cells.append(_percent_td(percentage, bg, fg, bold, font_size))
                    diff = ref_value - total_value
                    data_cells.append(_number_td(diff, prefix, bg, fg, bold, font_size))
                    data_cells.append(_sep_td())

            rows_html += f'<tr>{name_cell}{"".join(data_cells)}</tr>\n'

        return rows_html

    # -- Assemble full HTML document -------------------------------------------
    target_date = target_dates[0]

    html_parts = [
        "<!DOCTYPE html>\n",
        '<html lang="en">\n',   
        "<head>\n",
        '  <meta charset="UTF-8">\n',
        f'  <title>Accounts Summary Report - {target_date.strftime("%Y-%m-%d")}</title>\n',
        "  <style>\n",
        "    body { font-family: Calibri; font-size: 14px; margin: 6px; background: #FFFFFF; border-spacing: 0; }\n",
        "    table { border-collapse: collapse; table-layout: fixed }\n",
        "    td, th { border: none; }\n",
        "  </style>\n",
        "</head>\n",
        "<body>\n",
        "<table>\n",
        _build_colgroup(),
        "<tbody>\n",
        _build_report_header(target_date),
        _build_currency_header_row(),
        _build_currency_data_rows(),
        _build_blank_separator_row(),
        _build_account_header_row(),
        _build_account_data_rows(),
        "</tbody>\n",
        "</table>\n",
        "</body>\n",
        "</html>\n",
    ]

    with open(html_filename, "w", encoding="utf-8") as f:
        f.write("".join(html_parts))


# ==== MAIN PROCESSING ===========================================================================

def main():
    """Entry point. Also registered as the `gnucash-accounts-report` console command
    (see pyproject.toml) once the package is installed with `pip install -e .`."""

    report_parameters = rp.get_report_parameters(
                                report_name="Accounts_Summary", 
                                description="Account Report - Account balances at a given date from a GnuCash XML database",
                                usage="accounts_report.py [output_format] [target_date] [max_level] [all_branch_level1]")

    if report_parameters["processing_report"]:
        print("Processing Account Report from", report_parameters["gnucash_book"])

        target_date = report_parameters["target_date"]
        max_level = report_parameters["max_level"]
        all_branch_level1 = report_parameters["all_branch_level1"]
        output_format = report_parameters["output_format"]
        gnucash_book = report_parameters["gnucash_book"]
        html_filename = report_parameters["html_filename"]
        xlsx_filename = report_parameters["xlsx_filename"]

        # -----------------------------------------------------------------------
        # 1. Calculate totals for all accounts and currencies
        # -----------------------------------------------------------------------

        # Auxiliary variables to capture multiple snapshots in one pass.
        # Index 0 = reference date (current), 1 = BoM, 2 = BoY; extend as needed.
        target_dates = [
            target_date,
            target_date.replace(day=1) - timedelta(days=1),          # End of previous month (BoM)
            target_date.replace(month=1, day=1) - timedelta(days=1),  # End of previous year (BoY)
        ]
        date_suffix_labels = [dt.strftime("%Y_%m_%d") for dt in target_dates]
        blocks     = len(target_dates)
        block_cols = blocks * 4  # Total data columns
        actypes_to_include = ["ASSET", "BANK", "CASH", "CREDIT","LIABILITY", "MUTUAL", "STOCK"]

        _, _, hist_acc_metrics, hist_cur_metrics = account_position.generate_accounts_position(gnucash_book, target_dates, actypes_to_include, all_branch_level1)

        # Filter out accounts with zero market value across all target dates
        market_value_cols = ["market_value_" + sl for sl in date_suffix_labels]
        hist_acc_metrics = hist_acc_metrics[(hist_acc_metrics[market_value_cols] != 0).any(axis=1)]

        # -----------------------------------------------------------------------
        # 2. Create report in the chosen format
        # -----------------------------------------------------------------------
        if output_format == "excel":
            export_data_to_excel(
                xlsx_filename, hist_acc_metrics, hist_cur_metrics,
                target_dates, date_suffix_labels, max_level, blocks, block_cols
            )
            xlsx.open_excel(xlsx_filename)
        else:
            export_data_to_html(
                html_filename, hist_acc_metrics, hist_cur_metrics,
                target_dates, date_suffix_labels, max_level, blocks, block_cols
            )
            webbrowser.open(Path(html_filename).as_uri())


if __name__ == "__main__":
    main()
