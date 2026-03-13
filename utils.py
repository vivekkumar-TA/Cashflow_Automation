import os
import numpy as np
import pandas as pd
import datetime as dt

import yaml
import box

import xlwings as xw


def get_week_number_from_date_str(date_str):
    date = dt.datetime.strptime(date_str, "%d.%m.%Y")
    week_num = date.strftime("%U")
    return week_num


def get_week_start_date(week_number: int, year: int):
    day_of_week = 0

    date_str = f"{year}-{week_number}-{day_of_week}"
    week_start_date = dt.datetime.strptime(date_str, "%Y-%U-%w").date()
    return week_start_date


def get_year_from_date_str(date_str):
    date = dt.datetime.strptime(date_str, "%d.%m.%Y")
    year = date.year
    return year


def ordinal_suffix(day):
    if 10 < day < 14:
        return "th"
    if day % 10 == 1:
        return "st"
    if day % 10 == 2:
        return "nd"
    if day % 10 == 3:
        return "rd"
    return "th"


def format_date_for_header(week_start_date):
    format_style = "%d{suffix} %b %Y"
    formatted_date = week_start_date.strftime(format_style).replace(
        "{suffix}", ordinal_suffix(week_start_date.day)
    )
    return formatted_date


def format_date_as_dot_seperated(date):
    return date.strftime("%d.%m.%Y")


def format_date_for_sheet_name(week_start_date):
    return format_date_as_dot_seperated(week_start_date)


def get_summary_week_header(date_str):
    week_number = get_week_number_from_date_str(date_str)
    year = get_year_from_date_str(date_str)
    week_st_date = get_week_start_date(week_number, year)

    date_part = format_date_for_header(week_st_date)
    return f"Week # {week_number} - {date_part}"


def get_summary_sheet_name(date_str):
    week_number = get_week_number_from_date_str(date_str)
    year = get_year_from_date_str(date_str)
    week_st_date = get_week_start_date(week_number, year)
    return format_date_for_sheet_name(week_st_date)


def separate_principal_interest(total):
    abs_total = abs(total)
    denominations = [10_000_000, 1_000_000, 100_000, 50_000, 10_000, 5_000, 1_000]

    for unit in denominations:
        principal = round(total / unit) * unit
        interest = total - principal

        if abs(interest) < (0.09 * abs_total):
            return int(principal), round(interest, 2)

    return int(total), 0


def add_df_to_excel(file_path, df, sheet_name):
    app = None
    try:
        if (
            not os.path.exists(os.path.dirname(file_path))
            and os.path.dirname(file_path) != ""
        ):
            raise FileNotFoundError(f"The directory for '{file_path}' does not exist.")

        app = xw.App(visible=False, add_book=False)

        if os.path.exists(file_path):
            wb = app.books.open(file_path)
        else:
            print(f"File not found. Creating new workbook at {file_path}")
            wb = app.books.add()
            wb.save(file_path)

        try:
            if sheet_name in [sh.name for sh in wb.sheets]:
                ws = wb.sheets[sheet_name]
                ws.clear_contents()  # Clear old data before writing new
            else:
                ws = wb.sheets.add(sheet_name, after=wb.sheets[-1])
        except Exception as e:
            print(f"Error handling sheet '{sheet_name}': {e}")
            return

        ws.range("A1").options(pd.DataFrame, index=False).value = df
        ws.autofit()

        wb.save()
        print(f"Success: Sheet '{sheet_name}' updated in {file_path}")

    except Exception as e:
        print(f"An error occurred: {e}")

    finally:
        if app:
            app.quit()
            pass


def map_content(text, mapping):
    for sub, mapped in mapping.items():
        # if sub in text:   # case-insensitive
        #     return mapped
        if isinstance(text, str):
            if sub.lower() in text.lower():
                return mapped
    # return None
    return None


def get_bank_entries(file_path, sheet_name):
    bank_entries_temp = pd.read_excel(file_path, sheet_name=sheet_name)
    mask = bank_entries_temp.apply(
        lambda row: row.astype(str).str.strip().eq("Date")
    ).any(axis=1)
    if not mask.any():
        raise ValueError("No 'Date' header found in the sheet!")

    header_row = mask.idxmax()
    Bank_Entry_df = pd.read_excel(
        file_path, sheet_name=sheet_name, skiprows=header_row + 1, skipfooter=3
    )
    Bank_Entry_df.rename(columns={"Unnamed: 2": "Content"}, inplace=True)
    return Bank_Entry_df


def calculate_total_by_transaction_type(df, type):
    # print('Entered Function')
    filtered_data = df[(df["Final_Mapping"] == type)]
    filtered_data.head()

    total_credit = filtered_data["Credit"].sum()
    # print(total_credit)
    total_debit = filtered_data["Debit"].sum()
    # print(total_debit)

    return total_credit - total_debit


def copy_sheet_between_files(source_path, source_sheet_name, dest_path, new_sheet_name):
    with xw.App(visible=False) as app:
        wb_source = app.books.open(source_path)
        if os.path.exists(dest_path):
            wb_dest = app.books.open(dest_path)
        else:
            # Create a brand new workbook if it's missing
            wb_dest = app.books.add()
            wb_dest.save(dest_path)

        source_sheet = wb_source.sheets[source_sheet_name]

        if new_sheet_name not in [sh.name for sh in wb_dest.sheets]:
            source_sheet.copy(after=wb_dest.sheets[-1], name=new_sheet_name)
            wb_dest.save()
            print(f"Sheet '{new_sheet_name}' copied to destination.")
        else:
            print(f"Sheet '{new_sheet_name}' already exists in destination.")

        wb_source.close()


def manual_rule_MF(df):
    df["Final_Mapping"] = np.where(
        ((df["Final_Mapping"] == "MF") & (df["Credit"].isna())),
        "MF Redemption",
        df["Final_Mapping"],
    )
    df["Final_Mapping"] = np.where(
        ((df["Final_Mapping"] == "MF") & (df["Debit"].isna())),
        "MF Investment",
        df["Final_Mapping"],
    )
    return df


def manual_rule_Intercompany(df):
    df["Final_Mapping"] = np.where(
        ((df["Final_Mapping"] == "Intercompany") & (df["Credit"].isna())),
        "Intercompany reciept",
        df["Final_Mapping"],
    )
    df["Final_Mapping"] = np.where(
        ((df["Final_Mapping"] == "Intercompany") & (df["Debit"].isna())),
        "Intercompany Payments",
        df["Final_Mapping"],
    )
    return df


def manual_rule_Salary(df):
    df["Date_of_Month"] = df["Date"].dt.strftime("%d").astype("int64")
    # df['Final_Mapping'] = np.where(((df['Final_Mapping']=='Salary') & (df['Credit'].isna())), 'Intercompany reciept', df['Final_Mapping'])
    df["Final_Mapping"] = np.where(
        (
            (df["Final_Mapping"] == "Salary")
            & ((df["Date_of_Month"] > 6) & (df["Date_of_Month"] < 26))
        ),
        "Employee receipt",
        df["Final_Mapping"],
    )
    return df


def get_unmapped_records(df):
    df = df[df["Final_Mapping"].isna()]
    return df["Content"]


def get_records_of_current_timeline(df, start_date_str, end_date_str):
    start_week_num = get_week_number_from_date_str(start_date_str)
    start_year = get_year_from_date_str(start_date_str)
    timeline_start_date = get_week_start_date(start_week_num, start_year)

    end_week_num = get_week_number_from_date_str(end_date_str)
    end_year = get_year_from_date_str(end_date_str)
    timeline_end_date = get_week_start_date(end_week_num, end_year)

    required_transactions = df[
        (df["Date"].dt.date >= timeline_start_date)
        & (df["Date"].dt.date <= timeline_end_date)
    ]
    return required_transactions


def get_opening_balance(df):
    ob_transactions = df[df["Final_Mapping"] == "Opening Balance"]
    # print(ob_transactions.head())
    # print(ob_transactions['Credit'].sum())
    # print(ob_transactions['Debit'].sum())
    opening_balance_total = (
        ob_transactions["Debit"].sum() - ob_transactions["Credit"].sum()
    )
    return opening_balance_total
