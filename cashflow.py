import os
import numpy as np
import pandas as pd
import datetime as dt

import yaml
import box

import xlwings as xw

from utils import *
from rules import *

if __name__ == "__main__":
    with open("config.yaml", "r") as file:
        config_data = box.Box.from_yaml(
            filename="./config.yaml", Loader=yaml.SafeLoader
        )

    master_summary_sheet_path = config_data.summary_master.path
    master_summary_sheet_name = config_data.summary_master.sheet

    citi_path = config_data.citi_enteries.path
    citi_sheet_name = config_data.citi_enteries.sheet

    hdfc_path = config_data.hdfc_enteries.path
    hdfc_sheet_name = config_data.hdfc_enteries.sheet

    odbc_path = config_data.odbc.path
    odbc_sheet_name = config_data.odbc.sheet

    timeline_start_date = config_data.timeline.start_date
    timeline_end_date = config_data.timeline.end_date

    conversion_rate = config_data.conversion_rate.usd_to_inr

    output_file_name = config_data.output_file.path

    citi_data = get_bank_entries(citi_path, citi_sheet_name)
    hdfc_data = get_bank_entries(hdfc_path, hdfc_sheet_name)
    bank_entry_df = pd.concat([citi_data, hdfc_data], ignore_index=True)
    ODBC_df = pd.read_excel(odbc_path, sheet_name=odbc_sheet_name, skiprows=1).drop(
        columns={"Ledger.`$_ClosingBalance`"}
    )

    bank_entry_odbc_merged_df = bank_entry_df.merge(
        ODBC_df, left_on="Content", right_on="Ledger.`$Name`", how="left"
    )

    bank_entry_odbc_merged_df["content_map"] = bank_entry_odbc_merged_df.apply(
        lambda x: map_content(x["Content"], content_dict), axis=1
    )
    bank_entry_odbc_merged_df["parent_map"] = bank_entry_odbc_merged_df.apply(
        lambda x: map_content(x["Ledger.`$Parent`"], odbc_parent_dict), axis=1
    )
    bank_entry_odbc_merged_df["primary_map"] = bank_entry_odbc_merged_df.apply(
        lambda x: map_content(x["Ledger.`$_PrimaryGroup`"], odbc_primary_group_dict),
        axis=1,
    )

    bank_entry_odbc_merged_df["Initial_Mapping"] = (
        bank_entry_odbc_merged_df["content_map"]
        .fillna(bank_entry_odbc_merged_df["parent_map"])
        .fillna(bank_entry_odbc_merged_df["primary_map"])
    )

    bank_entry_odbc_merged_df["Final_Mapping"] = bank_entry_odbc_merged_df[
        "Initial_Mapping"
    ]

    bank_entry_odbc_merged_df = manual_rule_MF(bank_entry_odbc_merged_df)
    bank_entry_odbc_merged_df = manual_rule_Intercompany(bank_entry_odbc_merged_df)
    bank_entry_odbc_merged_df = manual_rule_Salary(bank_entry_odbc_merged_df)

    unmapped_records = get_unmapped_records(bank_entry_odbc_merged_df)

    bank_entry_odbc_merged_df["Final_Mapping"].fillna("Others", inplace=True)
    bank_entry_odbc_merged_df["Final_Mapping"] = np.where(
        (
            (bank_entry_odbc_merged_df["Vch Type"] == "Contra")
            & (bank_entry_odbc_merged_df["Final_Mapping"] == "Others")
        ),
        pd.NA,
        bank_entry_odbc_merged_df["Final_Mapping"],
    )

    opening_balance = get_opening_balance(bank_entry_odbc_merged_df)

    relevent_transactions = get_records_of_current_timeline(
        bank_entry_odbc_merged_df, timeline_start_date, timeline_end_date
    )
    finance_grouped = relevent_transactions.groupby(
        ["Final_Mapping"], as_index=False
    ).agg(Credit=("Credit", "sum"), Debit=("Debit", "sum"))

    summary_sheet = get_summary_sheet_name(timeline_start_date)

    copy_sheet_between_files(
        master_summary_sheet_path,
        master_summary_sheet_name,
        output_file_name,
        summary_sheet,
    )

    inward_remitt = "Inward Remittance: Required Cash Flow for Week"
    gain_usd = "Gain on USD Transfer"
    gain_mf_redem = "Gain on MF Redemption"
    mf_redem = "MF Redemption"

    with xw.App(visible=False) as app:
        wb = app.books.open(output_file_name)
        sheet = wb.sheets[summary_sheet]

        # b4_val = sheet.range('B4').value
        # week_num = int(b4_val.split('# ')[1].split(' -')[0] if b4_val else None)
        # print(week_num)
        # special cells
        def list_all_cell_with_value(sheet_obj, search_string):
            all_values = sheet_obj.used_range.value
            start_row = sheet_obj.used_range.row
            start_col = sheet_obj.used_range.column
            found_cells = []

            for r_idx, row in enumerate(all_values):
                for c_idx, value in enumerate(row):
                    if value and search_string == str(value):
                        found_cells.append(
                            sheet_obj.range(start_row + r_idx, start_col + c_idx)
                        )

            found_cells.sort(key=lambda x: x.column)
            return found_cells

        inward_remitt_cell = None
        gain_usd_cell = None
        usd_exc_value = 0

        # all_values = sheet.used_range.value

        # start_row = sheet.used_range.row
        # start_col = sheet.used_range.column

        # all_week_cells = []

        # for r_idx, row in enumerate(all_values):
        #     for c_idx, value in enumerate(row):
        #         if value and "Week #" in str(value):
        #             cell = sheet.range(start_row + r_idx, start_col + c_idx)
        #             all_week_cells.append(cell)

        # all_week_cells.sort(key=lambda x: x.column)

        all_conversion_rate_cells = list_all_cell_with_value(sheet, "<Conversion_rate>")
        for cell in all_conversion_rate_cells:
            print(cell)
        print("found all Conversion_rate cells")

        if all_conversion_rate_cells:
            target_conversion_cell = all_conversion_rate_cells[0]
            print(target_conversion_cell)
            print(conversion_rate)
            target_conversion_cell.value = conversion_rate

        all_week_cells = list_all_cell_with_value(sheet, "Week # <Week Num> - <Date>")
        for cell in all_week_cells:
            print(cell)
        print("found all Week #")

        if all_week_cells:
            target_week_header = all_week_cells[0]
            print(target_week_header)
            week_header_value = get_summary_week_header(timeline_start_date)
            print(week_header_value)
            target_week_header.value = week_header_value
            wb.save()

        # all_nxt_week_cells = list_all_cell_with_value(sheet, "Week # <Next Week Num> - <Next Date>")

        # if all_nxt_week_cells:
        #     target_nxt_week_header = all_nxt_week_cells[0]
        #     print(target_nxt_week_header)
        #     nxt_week_header_value = get_summary_week_header(week_num+1, year)
        #     print(nxt_week_header_value)
        #     target_nxt_week_header.value = nxt_week_header_value
        #     wb.save()

        # Opening Balance
        # 2. Get the top-left coordinate of the used range
        start_row = sheet.used_range.row
        start_col = sheet.used_range.column

        # all_opening_balance = []

        # # 3. Search the Python list (extremely fast)
        # for r_idx, row in enumerate(all_values):
        #     for c_idx, value in enumerate(row):
        #         if value == "Opening balance of cash":
        #             # Convert the list index back to an Excel cell object
        #             cell = sheet.range(start_row + r_idx, start_col + c_idx)
        #             all_opening_balance.append(cell)

        # # Now sort them as before
        # all_opening_balance.sort(key=lambda x: x.column)

        all_opening_balance = list_all_cell_with_value(sheet, "Opening balance of cash")
        for cell in all_opening_balance:
            print(cell)
        print("found all opening balance")

        if all_opening_balance:
            target_header = all_opening_balance[0]
            print(f"Targeting Opening balance block at {target_header.address}")
            category_name = "Opening Balance"
            target_value_cell = target_header.offset(0, 2)
            total = opening_balance
            target_value_cell.value = total
            print(category_name, total)

        # all_inflows = []

        # for r_idx, row in enumerate(all_values):
        #     for c_idx, value in enumerate(row):
        #         if value == "Fund Inflow":
        #             cell = sheet.range(start_row + r_idx, start_col + c_idx)
        #             all_inflows.append(cell)

        # all_inflows.sort(key=lambda x: x.column)

        all_inflows = list_all_cell_with_value(sheet, "Fund Inflow")
        for cell in all_inflows:
            print(cell)
        print("found all inflows")

        if all_inflows and timeline_start_date:
            target_header = all_inflows[0]
            print(f"Targeting Inflow block at {target_header.address}")

            current_row = target_header.offset(1, 0)

            while current_row.value is not None:
                category_name = current_row.value
                target_value_cell = current_row.offset(0, 2)
                total = calculate_total_by_transaction_type(
                    relevent_transactions, category_name
                )
                target_value_cell.value = total
                print(category_name, total)
                if category_name == inward_remitt:
                    target_value_cell = current_row.offset(0, 2)
                    usd_exc_value = target_value_cell.value
                    left_cell = current_row.offset(0, 1)
                    target_value_cell.formula = (
                        f"={left_cell.get_address(False, False)}"
                    )
                    inward_remitt_cell = current_row
                elif category_name == gain_usd:
                    gain_usd_cell = current_row
                elif category_name == gain_mf_redem:
                    gain_mf_redem_cell = current_row
                elif category_name == mf_redem:
                    mf_redeem_cell = current_row.offset(0, 2)
                    total_val = mf_redeem_cell.value
                    principal_amount, gain_mf_redem_val = separate_principal_interest(
                        total_val
                    )
                    mf_redeem_cell.value = principal_amount

                current_row = current_row.offset(1, 0)

            if (
                (gain_usd_cell is not None)
                and (usd_exc_value is not None)
                and (inward_remitt_cell is not None)
            ):
                inward_remitt_value_cell = inward_remitt_cell.offset(0, 2)
                gain_usd_value_cell = gain_usd_cell.offset(0, 2)
                gain_usd_value_cell.value = (
                    usd_exc_value - inward_remitt_value_cell.value
                )

            if (gain_mf_redem is not None) and (gain_mf_redem_val is not None):
                gain_mf_redem_value_cell = gain_mf_redem_cell.offset(0, 2)
                gain_mf_redem_value_cell.value = gain_mf_redem_val

            wb.save()
            print("Successfully mapped and updated the first Inflow block.")
        else:
            print("Error: Could not find 'Fund Inflow' header or Week Number.")

        # # 2. Get the top-left coordinate of the used range
        # start_row = sheet.used_range.row
        # start_col = sheet.used_range.column

        # all_outflow = []

        # # 3. Search the Python list (extremely fast)
        # for r_idx, row in enumerate(all_values):
        #     for c_idx, value in enumerate(row):
        #         if value == "Funds Outflow":
        #             # Convert the list index back to an Excel cell object
        #             cell = sheet.range(start_row + r_idx, start_col + c_idx)
        #             all_outflow.append(cell)

        # # Now sort them as before
        # all_outflow.sort(key=lambda x: x.column)

        all_outflow = list_all_cell_with_value(sheet, "Funds Outflow")
        for cell in all_outflow:
            print(cell)
        print("found all outflows")

        if all_outflow and timeline_start_date:
            target_header = all_outflow[0]
            print(f"Targeting Inflow block at {target_header.address}")

            current_row = target_header.offset(1, 0)

            while current_row.value is not None:
                category_name = current_row.value
                target_value_cell = current_row.offset(0, 2)
                total = calculate_total_by_transaction_type(
                    relevent_transactions, category_name
                )
                target_value_cell.value = total
                print(category_name, total)

                current_row = current_row.offset(1, 0)

            if all_outflow and timeline_start_date:
                target_header = all_outflow[0]

                current = target_header.offset(1, 0)
                rows_to_delete = []

                while current.value is not None:
                    result_value = current.offset(0, 2).value
                    if result_value == 0 or result_value is None:
                        rows_to_delete.append(current.row)
                    current = current.offset(1, 0)

                for row_idx in sorted(rows_to_delete, reverse=True):
                    sheet.range(f"{row_idx}:{row_idx}").delete()
                    print("deleting row", row_idx)

            if all_inflows and timeline_start_date:
                target_header = all_inflows[0]

                current = target_header.offset(1, 0)
                rows_to_delete = []
                protected_rows = [
                    inward_remitt_cell.row,
                    gain_usd_cell.row,
                    gain_mf_redem_cell.row,
                    mf_redeem_cell.row,
                ]

                while current.value is not None:
                    result_value = current.offset(0, 2).value
                    if (result_value == 0 or result_value is None) and (
                        current.row not in protected_rows
                    ):
                        rows_to_delete.append(current.row)
                    current = current.offset(1, 0)

                for row_idx in sorted(rows_to_delete, reverse=True):
                    sheet.range(f"{row_idx}:{row_idx}").delete()
                    print("deleting row", row_idx)

            wb.save()

            print("Successfully mapped and updated the first Fund Outflow block.")
        else:
            print("Error: Could not find 'Outflow' header or Week Number.")

    others_enteries = relevent_transactions[
        relevent_transactions["Final_Mapping"] == "Others"
    ]

    other_summ = others_enteries.groupby(["Content", "Vch No."], as_index=False).agg(
        Credit=("Credit", "sum"), Debit=("Debit", "sum")
    )

    other_summ["Amount"] = other_summ["Credit"] - other_summ["Debit"]

    add_df_to_excel(output_file_name, other_summ, f"Others-Summary_{summary_sheet}")
