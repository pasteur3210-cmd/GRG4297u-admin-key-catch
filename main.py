import csv
import sys
from pathlib import Path
from openpyxl import Workbook


REQUIRED_COLUMNS = [
    "Board ID",
    "SN",
    "User_Password",
    "PowerUser_Level_Key",
    "Admin_Level_Key",
]


def normalize_text(value):
    if value is None:
        return ""
    return str(value).strip()


def read_csv_file(input_csv: Path):
    rows = []

    with input_csv.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)

        if reader.fieldnames is None:
            raise ValueError("CSV 沒有標題列。")

        headers = [normalize_text(h) for h in reader.fieldnames]

        missing = [col for col in REQUIRED_COLUMNS if col not in headers]
        if missing:
            raise ValueError(f"CSV 缺少必要欄位: {', '.join(missing)}")

        for row in reader:
            item = {
                "Board ID": normalize_text(row.get("Board ID")),
                "SN": normalize_text(row.get("SN")),
                "User_Password": normalize_text(row.get("User_Password")),
                "PowerUser_Level_Key": normalize_text(row.get("PowerUser_Level_Key")),
                "Admin_Level_Key": normalize_text(row.get("Admin_Level_Key")),
            }
            rows.append(item)

    return rows


def write_output_csv(rows, output_csv: Path):
    with output_csv.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=REQUIRED_COLUMNS)
        writer.writeheader()
        writer.writerows(rows)


def write_output_xlsx(rows, output_xlsx: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Result"

    ws.append(REQUIRED_COLUMNS)

    for row in rows:
        ws.append([
            row["Board ID"],
            row["SN"],
            row["User_Password"],
            row["PowerUser_Level_Key"],
            row["Admin_Level_Key"],
        ])

    wb.save(output_xlsx)


def ask_input_path():
    print("請輸入 CSV 檔案路徑，例如: input.csv")
    value = input("Input CSV: ").strip().strip('"')
    return Path(value)


def main():
    try:
        if len(sys.argv) >= 2:
            input_csv = Path(sys.argv[1])
        else:
            input_csv = ask_input_path()

        if not input_csv.exists():
            raise FileNotFoundError(f"找不到檔案: {input_csv}")

        rows = read_csv_file(input_csv)

        output_dir = input_csv.parent
        output_csv = output_dir / f"{input_csv.stem}_ProgramA_Output.csv"
        output_xlsx = output_dir / f"{input_csv.stem}_ProgramA_Output.xlsx"

        write_output_csv(rows, output_csv)
        write_output_xlsx(rows, output_xlsx)

        print("")
        print("處理完成")
        print(f"共輸出 {len(rows)} 筆資料")
        print(f"CSV : {output_csv}")
        print(f"XLSX: {output_xlsx}")

    except Exception as e:
        print("")
        print("執行失敗")
        print(str(e))

    input("")
    

if __name__ == "__main__":
    main()