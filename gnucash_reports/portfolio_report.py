# ===============================================================================================
# portfolio_report.py
# -----------------------------------------------------------------------------------------------
# Create report of portfolio assets from GnuCash
# ===============================================================================================

PROGRAM_VERSION = "V1.1 - 2026-08-12"

# ===== Bootstrap: allow running this file directly ==============================================
# If launched as `python portfolio_report.py` (or VS Code's "Run Python File" button) instead of
# `python -m gnucash_reports.portfolio_report` or the installed `gnucash-portfolio-report` command,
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
from datetime import timedelta, datetime, time

# Excel and web libraries
import xlsxwriter
import webbrowser

# GnuCash library
from gnucashxml import account_position
from common_functions import excel_functions as xlsx
from gnucash_reports import report_parameters as rp
from common_functions import days_functions as dayf
from common_functions import holidays as hld


# ==== FUNCTIONS ================================================================================
def calculate_metric_delta(metric_to_compare, value_metric_r_date, value_metric_s_date):
    """Calculate the difference and percentage difference between two values based on the metric type."""
    delta = value_metric_r_date - value_metric_s_date
    
    if abs(value_metric_r_date) <= 1e-6:  value_metric_r_date = 0
    if abs(value_metric_s_date) <= 1e-6:  value_metric_s_date = 0
    if abs(delta) <= 1e-6:                delta = 0

    if metric_to_compare in ["realized_profit_percent", "total_profit_percent"]:
        delta *= -1
        pct_delta = 0
    elif value_metric_r_date == 0 and value_metric_s_date == 0:
        pct_delta = 0
    else:
        pct_delta = (delta / value_metric_s_date) if value_metric_s_date != 0 else "n/a"

    return delta, pct_delta


def export_data_to_excel(xlsx_filename, hist_acc_metrics, hist_cur_metrics,
                         target_dates, date_suffix_labels, max_level, metrics_to_compare, metrics_attribute_map):
    """Generate an Excel report using xlsxwriter."""

    writer = pd.ExcelWriter(xlsx_filename, engine='xlsxwriter')
    
    #-------------------------------------------------------------------------------------------------------------------------------
    # Load Excel formats 
    #-------------------------------------------------------------------------------------------------------------------------------
    workbook = writer.book
    worksheet = workbook.add_worksheet('Advanced_Portfolio')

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

    #-------------------------------------------------------------------------------------------------------------------------------
    # Generate Advanced_Portfolio sheet
    #-------------------------------------------------------------------------------------------------------------------------------
    report_columns = 22

    # Apply column sizes and basic background formats
    for c in range(report_columns):
        if c == 0:
            worksheet.set_column(c, c, 28)                      # Account name
        elif c == 1:
            worksheet.set_column(c, c, 12)                      # Shares
        elif c < 4 or c == 14:
            worksheet.set_column(c, c, 10)                      # Cost/Share, Price/Share
        elif c == 6 or c == 7 or c == 17 or c == 20:
            worksheet.set_column(c, c, 8)                       # % Val/Cos, % Portf, % Real_R, % Tot_R
        elif c == 9 or c == 10:
            worksheet.set_column(c, c, 17)                      # Cash In, Cash Out
        elif c == 8 or c == 15 or c == 18 or c == 21:
            worksheet.set_column(c, c, 1, w_separator_fmt)      # Column separator
        else:
            worksheet.set_column(c, c, 16)                      # Cost Basis, Market Value, Realized Gain, Unrealized Gain, Income, Fees, Realized Return, Total Return

    for c in range(22, 30):
        worksheet.set_column(c, c, 10, w_background_fmt)

    # Report Header
    worksheet.set_row(0, 20, w_header_fmt)
    worksheet.write(0, 0, "  ADVANCED PORTFOLIO REPORT - VALUES AT {}".format(target_dates[0].strftime('%d/%m/%Y')),
                    w_header_fmt)
    worksheet.set_row(1, 20, w_background_fmt)

    # Currencies section: titles
    titles = [
              "Currency", " ", " ", " ",
              "Cost Basis", "Market Value", "% Val/Cos", " ", " ",
              "Cash In", "Cash Out", "Realized Gain", "Unrealized Gain", "Income", "Fees", " ", 
              "Realized Return", "% Real_R", " ",
              "Total Return", "% Tot_R", " "
             ]
    w_title_currency_fmt = workbook.add_format(title_currency_fmt)
    worksheet.write_row(2, 0, titles, w_title_currency_fmt)
  
    # Currencies totals values
    sheet_row = 3
    w_text_fmt   = workbook.add_format(acc_level_fmt[0] | text_fmt   | {"bg_color": "#C00000"})
    w_number_fmt = workbook.add_format(acc_level_fmt[0] | number_curr_fmt | {"bg_color": "#C00000"})
    w_percentage_fmt = workbook.add_format(acc_level_fmt[0] | percentage_fmt | {"bg_color": "#C00000"})

    for cur in hist_cur_metrics.itertuples(index=False):

        cost_basis = getattr(cur, f"cost_basis_{date_suffix_labels[0]}") 
        market_value = getattr(cur, f"market_value_{date_suffix_labels[0]}")

        worksheet.write(sheet_row, 0, "  " + cur.currency, w_text_fmt)
        for i in range(1, 4):
            worksheet.write(sheet_row, i, " ", w_text_fmt)
        worksheet.write(sheet_row, 4, cost_basis, w_number_fmt)
        worksheet.write(sheet_row, 5, market_value, w_number_fmt)
        worksheet.write(sheet_row, 6, (market_value/cost_basis) - 1 if cost_basis != 0 else 0, w_percentage_fmt)
        worksheet.write(sheet_row, 7, " ", w_text_fmt)
        worksheet.write(sheet_row, 9, getattr(cur, f"cash_in_{date_suffix_labels[0]}"), w_number_fmt)
        worksheet.write(sheet_row, 10, getattr(cur, f"cash_out_{date_suffix_labels[0]}"), w_number_fmt)
        worksheet.write(sheet_row, 11, getattr(cur, f"realized_gain_{date_suffix_labels[0]}"), w_number_fmt)
        worksheet.write(sheet_row, 12, getattr(cur, f"unrealized_gain_{date_suffix_labels[0]}"), w_number_fmt)
        worksheet.write(sheet_row, 13, getattr(cur, f"income_{date_suffix_labels[0]}"), w_number_fmt)
        worksheet.write(sheet_row, 14, getattr(cur, f"fees_{date_suffix_labels[0]}"), w_number_fmt)
        worksheet.write(sheet_row, 16, getattr(cur, f"realized_return_{date_suffix_labels[0]}"), w_number_fmt)
        worksheet.write(sheet_row, 17, getattr(cur, f"realized_return_percent_{date_suffix_labels[0]}"), w_percentage_fmt)
        worksheet.write(sheet_row, 19, getattr(cur, f"total_return_{date_suffix_labels[0]}"), w_number_fmt)
        worksheet.write(sheet_row, 20, getattr(cur, f"total_return_percent_{date_suffix_labels[0]}"), w_percentage_fmt)
        
        sheet_row += 1

    # Separator between currencies and accounts
    worksheet.set_row(sheet_row, report_columns, w_background_fmt)
    sheet_row += 1

    # Accounts section: titles
    titles = [
              "Account", "Shares", "Cost/Share", "Price/Share",
              "Cost Basis", "Market Value", "% Val/Cos", "% Parent", " ",
              "Cash In", "Cash Out", "Realized Gain", "Unrealized Gain", "Income", "Fees", " ", 
              "Realized Return", "% Real_R", " ",
              "Total Return", "% Tot_R", " "
             ]
    w_title_account_fmt = workbook.add_format(title_account_fmt)
    worksheet.write_row(sheet_row, 0, titles, w_title_account_fmt)

    # Accounts totals formats
    w_acc_text_fmt         = []
    w_acc_number_fmt       = []
    w_acc_currency_fmt     = []
    w_acc_currency_usd_fmt = []
    w_acc_percentage_fmt   = []
    
    for i in range(len(acc_level_fmt)):
        w_acc_text_fmt.append(workbook.add_format(acc_level_fmt[i] | text_fmt))
        w_acc_number_fmt.append(workbook.add_format(acc_level_fmt[i] | number_fmt))
        w_acc_currency_fmt.append(workbook.add_format(acc_level_fmt[i] | currency_fmt))
        w_acc_currency_usd_fmt.append(workbook.add_format(acc_level_fmt[i] | currency_usd_fmt))
        w_acc_percentage_fmt.append(workbook.add_format(acc_level_fmt[i] | percentage_fmt))

    # Accounts totals values
    sheet_row += 1
    last_account_l1 = None
    last_account_l2 = None

    for acc in hist_acc_metrics.itertuples(index=False):
        lvl = acc.level - 1
        currency = acc.currency

        if lvl > (max_level - 1):
            continue

        if lvl == 0:
            current_account_l1 = acc.account_name
            if last_account_l1 is not None and current_account_l1 != last_account_l1:
                worksheet.set_row(sheet_row, 5)
                worksheet.write_row(sheet_row, 0, [" "] * report_columns, w_separator_fmt)
                sheet_row += 1
            last_account_l1 = current_account_l1
        elif lvl == 1 and max_level > 2:
            current_account_l2 = acc.account_name
            if last_account_l2 is not None and current_account_l2 != last_account_l2:
                worksheet.set_row(sheet_row, 5)
                worksheet.write_row(sheet_row, 0, [" "] * report_columns, w_separator_fmt)
                sheet_row += 1
            last_account_l2 = current_account_l2
        
        curr_fmt = w_acc_currency_usd_fmt[lvl] if currency == "USD" else w_acc_currency_fmt[lvl]

        shares = getattr(acc, f"quantity_{date_suffix_labels[0]}")
        cost_basis = getattr(acc, f"cost_basis_{date_suffix_labels[0]}") 
        market_value = getattr(acc, f"market_value_{date_suffix_labels[0]}")

        worksheet.write(sheet_row, 0, " " + "     " * lvl + acc.account_name, w_acc_text_fmt[lvl])
        worksheet.write(sheet_row, 1, shares, w_acc_number_fmt[lvl])
        worksheet.write(sheet_row, 2, cost_basis/shares if shares != 0 else 0, w_acc_number_fmt[lvl])
        worksheet.write(sheet_row, 3, market_value/shares if shares != 0 else 0, w_acc_number_fmt[lvl])
        worksheet.write(sheet_row, 4, cost_basis, curr_fmt)
        worksheet.write(sheet_row, 5, market_value, curr_fmt)
        worksheet.write(sheet_row, 6, (market_value/cost_basis) - 1 if cost_basis != 0 else 0, w_acc_percentage_fmt[lvl])
        worksheet.write(sheet_row, 7, (getattr(acc, f"share_of_commodity_pct_{date_suffix_labels[0]}") if lvl == 0
                                                    else getattr(acc, f"share_of_parent_pct_{date_suffix_labels[0]}")), 
                                                    w_acc_percentage_fmt[lvl])  
        worksheet.write(sheet_row, 9, getattr(acc, f"cash_in_{date_suffix_labels[0]}"), curr_fmt)
        worksheet.write(sheet_row, 10, getattr(acc, f"cash_out_{date_suffix_labels[0]}"), curr_fmt)
        worksheet.write(sheet_row, 11, getattr(acc, f"realized_gain_{date_suffix_labels[0]}"), curr_fmt)
        worksheet.write(sheet_row, 12, getattr(acc, f"unrealized_gain_{date_suffix_labels[0]}"), curr_fmt)
        worksheet.write(sheet_row, 13, getattr(acc, f"income_{date_suffix_labels[0]}"), curr_fmt)
        worksheet.write(sheet_row, 14, getattr(acc, f"fees_{date_suffix_labels[0]}"), curr_fmt)
        worksheet.write(sheet_row, 16, getattr(acc, f"realized_return_{date_suffix_labels[0]}"), curr_fmt)
        worksheet.write(sheet_row, 17, getattr(acc, f"realized_return_percent_{date_suffix_labels[0]}"), w_acc_percentage_fmt[lvl])
        worksheet.write(sheet_row, 19, getattr(acc, f"total_return_{date_suffix_labels[0]}"), curr_fmt)
        worksheet.write(sheet_row, 20, getattr(acc, f"total_return_percent_{date_suffix_labels[0]}"), w_acc_percentage_fmt[lvl])

        sheet_row += 1        
        
    worksheet.freeze_panes(7, 1)  # row 8 and column A are freezed
    worksheet.set_selection(7, 2, 7, 2) # Cursor is pointed in B8

    #-------------------------------------------------------------------------------------------------------------------------------
    # Generate Comparison Advanced_Portfolio ACTUAL vs DD/MM/YYYY sheets
    #-------------------------------------------------------------------------------------------------------------------------------
    sheets = range(1, len(target_dates))  # Exclude reference date
    num_metrics = len(metrics_to_compare)
    report_columns = 2 + (5 * num_metrics)

    report_date = target_dates[0].strftime('%d/%m/%Y')

    for sheet in sheets:
        
        sheet_date = target_dates[sheet].strftime('%d/%m/%Y')

        worksheet = workbook.add_worksheet('AP vs {}'.format(date_suffix_labels[sheet]))        
        # Report Header
        worksheet.set_row(0, 20, w_header_fmt)
        worksheet.write(0, 0, "  ADVANCED PORTFOLIO REPORT - {} vs {}".format(report_date, sheet_date),
                        w_header_fmt)
        worksheet.set_row(1, 20, w_background_fmt)
        worksheet.set_row(2, 20, w_background_fmt)

        # Apply column sizes, metrics titles and basic background formats
        worksheet.set_column(0, 0, 30)                      # Account name
        worksheet.set_column(1, 1, 1, w_separator_fmt)      # Column separator
        worksheet.write(2, 1, " ", w_separator_fmt)
        worksheet.set_row(3, 5)
        worksheet.write_row(3, 0, [" "] * report_columns, w_separator_fmt)
        worksheet.write_row(4, 0, ["Account"],  w_title_account_fmt)
        
        for m in range(num_metrics):
            col = 2 + m * 3
            
            if metrics_attribute_map[metrics_to_compare[m]][1] == "currency":         col_size = 17
            elif metrics_attribute_map[metrics_to_compare[m]][1] == "percentage":     col_size = 8
            else:                                                                     col_size = 11    
            
            worksheet.set_column(col, col, col_size)                   # Delta
            worksheet.set_column(col + 1, col + 1, 8)                  # % Delta
            worksheet.set_column(col + 2, col + 2, 1, w_separator_fmt) # Column separator

            worksheet.write(2, col, f" {metrics_attribute_map[metrics_to_compare[m]][0]}", w_text_fmt)
            worksheet.write(2, col + 1, "", w_text_fmt)
            worksheet.write(2, col + 2, " ", w_separator_fmt)

            worksheet.write(4, col, "Delta", w_title_account_fmt)
            worksheet.write(4, col + 1, "%", w_title_account_fmt)
            worksheet.write(4, col + 2, " ", w_title_account_fmt)

            # Accounts totals values
            sheet_row = 5
            last_account_l1 = None
            last_account_l2 = None

            # Put values for metrics selected for each account and date, and calculate deltas and % deltas
            for acc in hist_acc_metrics.itertuples():
                lvl = acc.level - 1
                currency = acc.currency

                if lvl > (max_level - 1):
                    continue

                if lvl == 0:
                    current_account_l1 = acc.account_name
                    if last_account_l1 is not None and current_account_l1 != last_account_l1:
                        worksheet.set_row(sheet_row, 5)
                        worksheet.write_row(sheet_row, 0, [" "] * report_columns, w_separator_fmt)
                        sheet_row += 1
                    last_account_l1 = current_account_l1
                elif lvl == 1 and max_level > 2:
                    current_account_l2 = acc.account_name
                    if last_account_l2 is not None and current_account_l2 != last_account_l2:
                        worksheet.set_row(sheet_row, 5)
                        worksheet.write_row(sheet_row, 0, [" "] * report_columns, w_separator_fmt)
                        sheet_row += 1
                    last_account_l2 = current_account_l2
                
                worksheet.write(sheet_row, 0, " " + "     " * lvl + acc.account_name, w_acc_text_fmt[lvl])
                
                if metrics_attribute_map[metrics_to_compare[m]][1] == "currency":         
                    metric_fmt = w_acc_currency_usd_fmt[lvl] if currency == "USD" else w_acc_currency_fmt[lvl]
                elif metrics_attribute_map[metrics_to_compare[m]][1] == "percentage":     
                    metric_fmt = w_acc_percentage_fmt[lvl]
                else:                              
                    metric_fmt = w_acc_number_fmt[lvl]
                
                value_metric_r_date = getattr(acc, f"{metrics_to_compare[m]}_{date_suffix_labels[0]}")
                value_metric_s_date = getattr(acc, f"{metrics_to_compare[m]}_{date_suffix_labels[sheet]}")

                delta, pct_delta = calculate_metric_delta(metrics_to_compare[m], value_metric_r_date, value_metric_s_date)

                worksheet.write(sheet_row, col, delta, metric_fmt)
                worksheet.write(sheet_row, col + 1, pct_delta, w_acc_percentage_fmt[lvl])

                sheet_row += 1    

        worksheet.freeze_panes(5, 2)  # row 6 and column 6 are freezed
        worksheet.set_selection(6, 2, 6, 2) # Cursor is pointed in 7C

    writer.close()


def export_data_to_html(html_filename, hist_acc_metrics, hist_cur_metrics,
                        target_dates, date_suffix_labels, max_level, metrics_to_compare, metrics_attribute_map):
    """Generate an HTML report with tabs matching the Excel layout."""

    # -- Shared HTML colors, number/percent formatting and <td> cell builders --
    # (moved to report_parameters.py so accounts_report.py and portfolio_report.py
    # don't each reimplement the same HTML styling/formatting logic)
    html_colors = rp.get_html_colors()
    COLOR_TITLE_BG     = html_colors["title_bg"]
    COLOR_TITLE_FG     = html_colors["title_fg"]
    COLOR_SEPARATOR    = html_colors["separator"]
    COLOR_BACKGROUND   = html_colors["background"]
    COLOR_CURRENCY_BG  = html_colors["currency_bg"]
    COLOR_CURRENCY_HDR = html_colors["currency_hdr"]
    COLOR_ACCOUNT_HDR  = html_colors["account_hdr"]
    COLOR_LEVEL0_BG    = html_colors["level0_bg"]
    COLOR_LEVEL0_FG    = html_colors["level0_fg"]
    COLOR_LEVELX_FG    = html_colors["levelx_fg"]
    COLOR_NEGATIVE     = html_colors["negative"]

    cell_helpers = rp.get_html_cell_helpers(default_font_size=13, padding="3px 6px", sep_width="8px")
    _td           = cell_helpers["td"]
    _sep_td       = cell_helpers["sep_td"]
    _cell_by_type = cell_helpers["cell_by_type"]

    # =========================================================================
    # TAB 1: Advanced_Portfolio
    # =========================================================================
    def _build_main_tab_html():
        report_date_str = target_dates[0].strftime('%d/%m/%Y')
        html = []
        html.append('<div id="tab-main" class="tab-content active">')
        html.append('<table>')

        # Header Row
        style_hdr = f"background:{COLOR_TITLE_BG};color:{COLOR_TITLE_FG};font-weight:bold;font-size:14px;padding:6px;text-align:left;"
        html.append(f'<tr><td colspan="22" style="{style_hdr}">&nbsp;&nbsp;ADVANCED PORTFOLIO REPORT - VALUES AT {report_date_str}</td></tr>')
        html.append(f'<tr style="height:10px;"><td colspan="22" style="background:{COLOR_BACKGROUND};"></td></tr>')

        # Currency Header Titles
        cur_titles = [
            "Currency", " ", " ", " ", "Cost Basis", "Market Value", "% Val/Cos", " ", " ",
            "Cash In", "Cash Out", "Realized Gain", "Unrealized Gain", "Income", "Fees", " ",
            "Realized Return", "% Real_R", " ", "Total Return", "% Tot_R", " "
        ]
        html.append('<tr>')
        for t in cur_titles:
            style_c = f"background:{COLOR_BACKGROUND};color:{COLOR_CURRENCY_HDR};font-weight:bold;text-align:center;font-size:12px;padding:4px;"
            html.append(f'<td style="{style_c}">{t}</td>')
        html.append('</tr>')

        # Currency Data Rows
        for cur in hist_cur_metrics.itertuples(index=False):
            cost_basis = getattr(cur, f"cost_basis_{date_suffix_labels[0]}")
            market_value = getattr(cur, f"market_value_{date_suffix_labels[0]}")
            val_cos = (market_value / cost_basis) - 1 if cost_basis != 0 else 0

            row = [
                _td(f"&nbsp;&nbsp;{cur.currency}", "left", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=13),
                _td("&nbsp;", "left", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG),
                _td("&nbsp;", "left", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG),
                _td("&nbsp;", "left", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG),
                _cell_by_type(cost_basis, "currency", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=13),
                _cell_by_type(market_value, "currency", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=13),
                _cell_by_type(val_cos, "percentage", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=13),
                _td("&nbsp;", "left", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG),
                _sep_td(),
                _cell_by_type(getattr(cur, f"cash_in_{date_suffix_labels[0]}"), "currency", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=13),
                _cell_by_type(getattr(cur, f"cash_out_{date_suffix_labels[0]}"), "currency", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=13),
                _cell_by_type(getattr(cur, f"realized_gain_{date_suffix_labels[0]}"), "currency", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=13),
                _cell_by_type(getattr(cur, f"unrealized_gain_{date_suffix_labels[0]}"), "currency", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=13),
                _cell_by_type(getattr(cur, f"income_{date_suffix_labels[0]}"), "currency", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=13),
                _cell_by_type(getattr(cur, f"fees_{date_suffix_labels[0]}"), "currency", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=13),
                _sep_td(),
                _cell_by_type(getattr(cur, f"realized_return_{date_suffix_labels[0]}"), "currency", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=13),
                _cell_by_type(getattr(cur, f"realized_return_percent_{date_suffix_labels[0]}"), "percentage", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=13),
                _sep_td(),
                _cell_by_type(getattr(cur, f"total_return_{date_suffix_labels[0]}"), "currency", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=13),
                _cell_by_type(getattr(cur, f"total_return_percent_{date_suffix_labels[0]}"), "percentage", COLOR_CURRENCY_BG, COLOR_LEVEL0_FG, bold=True, font_size=13),
                _sep_td()
            ]
            html.append(f'<tr>{"".join(row)}</tr>')

        # Separator Row
        html.append(f'<tr style="height:12px;"><td colspan="22" style="background:{COLOR_BACKGROUND};"></td></tr>')

        # Account Header Titles
        acc_titles = [
            "Account", "Shares", "Cost/Share", "Price/Share", "Cost Basis", "Market Value",
            "% Val/Cos", "% Parent", " ", "Cash In", "Cash Out", "Realized Gain", "Unrealized Gain",
            "Income", "Fees", " ", "Realized Return", "% Real_R", " ", "Total Return", "% Tot_R", " "
        ]
        html.append('<tr>')
        for t in acc_titles:
            style_a = f"background:{COLOR_BACKGROUND};color:{COLOR_ACCOUNT_HDR};font-weight:bold;text-align:center;font-size:12px;padding:4px;"
            html.append(f'<td style="{style_a}">{t}</td>')
        html.append('</tr>')

        # Account Data Rows
        last_account_l1 = None
        last_account_l2 = None

        for acc in hist_acc_metrics.itertuples(index=False):
            lvl = acc.level - 1
            currency = acc.currency

            if lvl > (max_level - 1):
                continue

            # Grouping separators
            if lvl == 0:
                current_account_l1 = acc.account_name
                if last_account_l1 is not None and current_account_l1 != last_account_l1:
                    html.append(f'<tr style="height:5px;"><td colspan="22" style="background:{COLOR_SEPARATOR};"></td></tr>')
                last_account_l1 = current_account_l1
            elif lvl == 1 and max_level > 2:
                current_account_l2 = acc.account_name
                if last_account_l2 is not None and current_account_l2 != last_account_l2:
                    html.append(f'<tr style="height:5px;"><td colspan="22" style="background:{COLOR_SEPARATOR};"></td></tr>')
                last_account_l2 = current_account_l2

            if lvl == 0:
                bg, fg, bold, font_sz = COLOR_LEVEL0_BG, COLOR_LEVEL0_FG, True, 13
            elif lvl == 1 and max_level > 2:
                bg, fg, bold, font_sz = COLOR_BACKGROUND, COLOR_LEVELX_FG, True, 12.5
            else:
                bg, fg, bold, font_sz = COLOR_BACKGROUND, COLOR_LEVELX_FG, False, 12

            prefix = "u$s " if currency == "USD" else "$"
            indent = "&nbsp;" + "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" * lvl
            shares = getattr(acc, f"quantity_{date_suffix_labels[0]}")
            cost_basis = getattr(acc, f"cost_basis_{date_suffix_labels[0]}")
            market_value = getattr(acc, f"market_value_{date_suffix_labels[0]}")
            val_cos = (market_value / cost_basis) - 1 if cost_basis != 0 else 0
            pct_parent = (getattr(acc, f"share_of_commodity_pct_{date_suffix_labels[0]}") if lvl == 0
                          else getattr(acc, f"share_of_parent_pct_{date_suffix_labels[0]}"))

            row = [
                _td(indent + acc.account_name, "left", bg, fg, bold, font_sz),
                _cell_by_type(shares, "number", bg, fg, bold, font_sz),
                _cell_by_type(cost_basis / shares if shares != 0 else 0, "number", bg, fg, bold, font_sz),
                _cell_by_type(market_value / shares if shares != 0 else 0, "number", bg, fg, bold, font_sz),
                _cell_by_type(cost_basis, "currency", bg, fg, bold, font_sz, prefix),
                _cell_by_type(market_value, "currency", bg, fg, bold, font_sz, prefix),
                _cell_by_type(val_cos, "percentage", bg, fg, bold, font_sz),
                _cell_by_type(pct_parent, "percentage", bg, fg, bold, font_sz),
                _sep_td(),
                _cell_by_type(getattr(acc, f"cash_in_{date_suffix_labels[0]}"), "currency", bg, fg, bold, font_sz, prefix),
                _cell_by_type(getattr(acc, f"cash_out_{date_suffix_labels[0]}"), "currency", bg, fg, bold, font_sz, prefix),
                _cell_by_type(getattr(acc, f"realized_gain_{date_suffix_labels[0]}"), "currency", bg, fg, bold, font_sz, prefix),
                _cell_by_type(getattr(acc, f"unrealized_gain_{date_suffix_labels[0]}"), "currency", bg, fg, bold, font_sz, prefix),
                _cell_by_type(getattr(acc, f"income_{date_suffix_labels[0]}"), "currency", bg, fg, bold, font_sz, prefix),
                _cell_by_type(getattr(acc, f"fees_{date_suffix_labels[0]}"), "currency", bg, fg, bold, font_sz, prefix),
                _sep_td(),
                _cell_by_type(getattr(acc, f"realized_return_{date_suffix_labels[0]}"), "currency", bg, fg, bold, font_sz, prefix),
                _cell_by_type(getattr(acc, f"realized_return_percent_{date_suffix_labels[0]}"), "percentage", bg, fg, bold, font_sz),
                _sep_td(),
                _cell_by_type(getattr(acc, f"total_return_{date_suffix_labels[0]}"), "currency", bg, fg, bold, font_sz, prefix),
                _cell_by_type(getattr(acc, f"total_return_percent_{date_suffix_labels[0]}"), "percentage", bg, fg, bold, font_sz),
                _sep_td()
            ]
            html.append(f'<tr>{"".join(row)}</tr>')

        html.append('</table>')
        html.append('</div>')
        return "".join(html)

    # =========================================================================
    # TAB 2+: AP vs YYYY_MM_DD Comparisons
    # =========================================================================
    def _build_comparison_tab_html(sheet_idx):
        sheet_date_str = target_dates[sheet_idx].strftime('%d/%m/%Y')
        report_date_str = target_dates[0].strftime('%d/%m/%Y')
        num_metrics = len(metrics_to_compare)
        total_cols = 2 + (3 * num_metrics)

        html = []
        html.append(f'<div id="tab-comp-{sheet_idx}" class="tab-content">')
        html.append('<table>')

        # Header Title Row
        style_hdr = f"background:{COLOR_TITLE_BG};color:{COLOR_TITLE_FG};font-weight:bold;font-size:14px;padding:6px;text-align:left;"
        html.append(f'<tr><td colspan="{total_cols}" style="{style_hdr}">&nbsp;&nbsp;ADVANCED PORTFOLIO REPORT - {report_date_str} vs {sheet_date_str}</td></tr>')
        html.append(f'<tr style="height:10px;"><td colspan="{total_cols}" style="background:{COLOR_BACKGROUND};"></td></tr>')

        # Metric Titles Row
        metric_title_cells = [
            _td("&nbsp;", "center", COLOR_BACKGROUND, COLOR_LEVELX_FG),
            _sep_td()
        ]
        for m in range(num_metrics):
            label = metrics_attribute_map[metrics_to_compare[m]][0]
            metric_title_cells.append(_td(f"<b>{label}</b>", "left", COLOR_CURRENCY_BG , COLOR_LEVEL0_FG, bold=True))
            metric_title_cells.append(_td("", "center", COLOR_CURRENCY_BG , COLOR_LEVEL0_FG))
            metric_title_cells.append(_sep_td())
        html.append(f'<tr>{"".join(metric_title_cells)}</tr>')

        # Subheaders Row
        subhdr_cells = [
            _td("Account", "center", COLOR_BACKGROUND, COLOR_ACCOUNT_HDR, bold=True),
            _sep_td()
        ]
        for m in range(num_metrics):
            subhdr_cells.append(_td("Delta", "center", COLOR_BACKGROUND, COLOR_ACCOUNT_HDR, bold=True))
            subhdr_cells.append(_td("%", "center", COLOR_BACKGROUND, COLOR_ACCOUNT_HDR, bold=True))
            subhdr_cells.append(_sep_td())
        html.append(f'<tr>{"".join(subhdr_cells)}</tr>')

        # Account Comparison Data Rows
        last_account_l1 = None
        last_account_l2 = None

        for acc in hist_acc_metrics.itertuples(index=False):
            lvl = acc.level - 1
            currency = acc.currency

            if lvl > (max_level - 1):
                continue

            if lvl == 0:
                current_account_l1 = acc.account_name
                if last_account_l1 is not None and current_account_l1 != last_account_l1:
                    html.append(f'<tr style="height:5px;"><td colspan="{total_cols}" style="background:{COLOR_SEPARATOR};"></td></tr>')
                last_account_l1 = current_account_l1
            elif lvl == 1 and max_level > 2:
                current_account_l2 = acc.account_name
                if last_account_l2 is not None and current_account_l2 != last_account_l2:
                    html.append(f'<tr style="height:5px;"><td colspan="{total_cols}" style="background:{COLOR_SEPARATOR};"></td></tr>')
                last_account_l2 = current_account_l2

            if lvl == 0:
                bg, fg, bold, font_sz = COLOR_LEVEL0_BG, COLOR_LEVEL0_FG, True, 13
            elif lvl == 1 and max_level > 2:
                bg, fg, bold, font_sz = COLOR_BACKGROUND, COLOR_LEVELX_FG, True, 12.5
            else:
                bg, fg, bold, font_sz = COLOR_BACKGROUND, COLOR_LEVELX_FG, False, 12

            prefix = "u$s " if currency == "USD" else "$"
            indent = "&nbsp;" + "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" * lvl

            row_cells = [
                _td(indent + acc.account_name, "left", bg, fg, bold, font_sz),
                _sep_td()
            ]

            for m in range(num_metrics):
                m_name = metrics_to_compare[m]
                m_type = metrics_attribute_map[m_name][1]

                val_r = getattr(acc, f"{m_name}_{date_suffix_labels[0]}")
                val_s = getattr(acc, f"{m_name}_{date_suffix_labels[sheet_idx]}")

                delta, pct_delta = calculate_metric_delta(metrics_to_compare[m], val_r, val_s)

                #pct_delta = 0 if pct_delta == "n/a" else pct_delta

                row_cells.append(_cell_by_type(delta, m_type, bg, fg, bold, font_sz, prefix))
                if pct_delta == "n/a":
                    row_cells.append(_td("n/a", "right", COLOR_BACKGROUND, COLOR_LEVELX_FG))
                else:
                    row_cells.append(_cell_by_type(pct_delta, "percentage", bg, fg, bold, font_sz))
                row_cells.append(_sep_td())

            html.append(f'<tr>{"".join(row_cells)}</tr>')

        html.append('</table>')
        html.append('</div>')
        return "".join(html)

    # -- Assemble tab navigation controls --
    tab_buttons = [
        '<button class="tab-button active" onclick="openTab(event, \'tab-main\')">Advanced_Portfolio</button>'
    ]
    for s in range(1, len(target_dates)):
        label = f"AP vs {date_suffix_labels[s]}"
        tab_buttons.append(f'<button class="tab-button" onclick="openTab(event, \'tab-comp-{s}\')">{label}</button>')

    # -- Construct HTML parts --
    html_doc = [
        "<!DOCTYPE html>\n",
        '<html lang="en">\n',
        "<head>\n",
        '  <meta charset="UTF-8">\n',
        f'  <title>Advanced Portfolio Report - {target_dates[0].strftime("%Y-%m-%d")}</title>\n',
        "  <style>\n",
        "    body { font-family: Calibri, sans-serif; font-size: 13px; margin: 10px; background: #FFFFFF; }\n",
        "    .tab-container { display: flex; border-bottom: 2px solid #1F497D; margin-bottom: 10px; }\n",
        "    .tab-button { background: #E0E0E0; border: none; outline: none; padding: 8px 16px; cursor: pointer; font-size: 13px; font-weight: bold; margin-right: 4px; border-radius: 4px 4px 0 0; }\n",
        "    .tab-button:hover { background: #D0D0D0; }\n",
        "    .tab-button.active { background: #1F497D; color: #FFFFFF; }\n",
        "    .tab-content { display: none; }\n",
        "    .tab-content.active { display: block; }\n",
        "    table { border-collapse: collapse; table-layout: auto; margin-bottom: 20px; }\n",
        "    td { border: none; }\n",
        "  </style>\n",
        "  <script>\n",
        "    function openTab(evt, tabId) {\n",
        "      var i, tabcontent, tabbuttons;\n",
        "      tabcontent = document.getElementsByClassName('tab-content');\n",
        "      for (i = 0; i < tabcontent.length; i++) {\n",
        "        tabcontent[i].classList.remove('active');\n",
        "      }\n",
        "      tabbuttons = document.getElementsByClassName('tab-button');\n",
        "      for (i = 0; i < tabbuttons.length; i++) {\n",
        "        tabbuttons[i].classList.remove('active');\n",
        "      }\n",
        "      document.getElementById(tabId).classList.add('active');\n",
        "      evt.currentTarget.classList.add('active');\n",
        "    }\n",
        "  </script>\n",
        "</head>\n",
        "<body>\n",
        '  <div class="tab-container">\n',
        "    " + "\n    ".join(tab_buttons) + "\n",
        "  </div>\n",
        _build_main_tab_html()
    ]

    for sheet_idx in range(1, len(target_dates)):
        html_doc.append(_build_comparison_tab_html(sheet_idx))

    html_doc.append("</body>\n</html>\n")

    with open(html_filename, "w", encoding="utf-8") as f:
        f.write("".join(html_doc))


# ==== MAIN PROCESSING ===========================================================================

def main():
    """Entry point. Also registered as the `gnucash-portfolio-report` console command
    (see pyproject.toml) once the package is installed with `pip install -e .`."""

    # Load settings
    holidays = hld.get_holidays()  # Load holidays table

    report_parameters = rp.get_report_parameters(
                                report_name="Advanced_Portfolio", 
                                description="Advanced Portfolio Report - Portfolio assets at a given date from a GnuCash XML database",
                                usage="portfolio_report.py [output_format] [target_date] [max_level] [all_branch_level1]",
                                max_level_default=3,
                                all_branch_level1_default=True)

    if report_parameters["processing_report"]:
        print("Processing Advanced Portfolio Report from", report_parameters["gnucash_book"])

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
        cut_off_time = "00:00" 
        datetime_ref = datetime.combine(target_date, time.min)

        target_dates = set()
        target_dates.add(target_date)
        target_dates.add(dayf.quote_date(datetime_ref - timedelta(days=1), holidays, cut_off_time))     # business day before reference date
        target_dates.add(target_date.replace(day=1) - timedelta(days=1))                                # End of previous month (BoM)
        target_dates.add(target_date.replace(month=1, day=1) - timedelta(days=1))                       # End of previous year (BoY)
        
        target_dates = list(sorted(target_dates, reverse=True))

        date_suffix_labels = [dt.strftime("%Y_%m_%d") for dt in target_dates]
        actypes_to_include = ["ASSET", "MUTUAL"]

        _, _, hist_acc_metrics, hist_cur_metrics = account_position.generate_accounts_position(gnucash_book, target_dates, actypes_to_include, all_branch_level1)

        # -----------------------------------------------------------------------
        # 2. Create report in the chosen format
        # -----------------------------------------------------------------------
        metrics_attribute_map = {
                "quantity": ["Shares", "number"],
                "price": ["Price/Share", "number"],
                "cost_basis": ["Cost Basis", "currency"],
                "market_value": ["Market Value", "currency"],
                "cash_in": ["Cash In", "currency"],
                "cash_out": ["Cash Out", "currency"],
                "realized_gain": ["Realized Gain", "currency"],
                "unrealized_gain": ["Unrealized Gain", "currency"],
                "income": ["Income", "currency"],
                "fees": ["Fees", "currency"],
                "total_gain": ["Total Gain", "currency"],
                "realized_return": ["Realized Return", "currency"],
                "realized_return_percent": ["Realized Return %", "percentage"],
                "realized_profit_percent": ["Realized Profit %", "percentage"],
                "total_return": ["Total Return", "currency"],
                "total_return_percent": ["Total Return %", "percentage"],
                "total_profit_percent": ["Total Profit %", "percentage"],
                "share_of_parent_pct": ["% of Parent Account", "percentage"]
            }
        
        metrics_to_compare = [
                "realized_return", 
                "realized_profit_percent",
                "total_return",
                "total_profit_percent", 
                "quantity", 
                "price", 
                "market_value", 
                "realized_gain", 
                "unrealized_gain", 
                "income", 
                "share_of_parent_pct"
            ]

        if output_format == "excel":
            export_data_to_excel(
                xlsx_filename, hist_acc_metrics, hist_cur_metrics,
                target_dates, date_suffix_labels, max_level, metrics_to_compare, metrics_attribute_map
            )
            xlsx.open_excel(xlsx_filename)
        else:
            export_data_to_html(
                html_filename, hist_acc_metrics, hist_cur_metrics,
                target_dates, date_suffix_labels, max_level, metrics_to_compare, metrics_attribute_map
            )
            webbrowser.open(Path(html_filename).as_uri())


if __name__ == "__main__":
    main()