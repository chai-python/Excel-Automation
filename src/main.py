import pandas as pd
import unicodedata
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from datetime import datetime

def generate_output_path(output_dir):
    now = datetime.now()
    timestamp = now.strftime("%Y%m%d_%H%M%S")
    filename = f"sales_report_{timestamp}.xlsx"

    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / filename

    counter = 1
    while output_path.exists():
        filename = f"sales_report_{timestamp}_{counter}.xlsx"
        output_path = output_dir / filename
        counter += 1

    return output_path

def load_excel_data(data_dir, required_columns):
    excel_files = [
        file for file in data_dir.glob("*.xlsx")
        if not file.name.startswith("~$")
    ]

    if not excel_files:
        print("Excelファイルが見つかりません。")
        raise SystemExit(1)

    dataframes = []

    for file in excel_files:
        try:
            df = pd.read_excel(file)
        except Exception as e:
            print("Excelファイルの読み込みに失敗しました。")
            print("ファイル名：", file.name)
            print(e)
            raise SystemExit(1)

        actual_columns = df.columns
        missing_columns = []

        for column in required_columns:
            if column not in actual_columns:
                missing_columns.append(column)

        if missing_columns:
            print("ファイル名：", file.name)
            print("必須列が不足しています。")
            for column in missing_columns:
                print("不足している列: ", column)
            raise SystemExit(1)
        else:
            print("必須列はすべて揃っています。")

        df["元ファイル名"] = file.name
        dataframes.append(df)

    df = pd.concat(dataframes, ignore_index=True)

    return df, len(excel_files)

def validate_data(df):
    quantity_numeric = pd.to_numeric(df["数量"], errors="coerce")
    price_numeric = pd.to_numeric(df["単価"], errors="coerce")

    # 異常判断
    quantity_invalid = (df["数量"].notna()) & (quantity_numeric.isna())
    price_invalid = (df["単価"].notna()) & (price_numeric.isna())

    quantity_missing = df["数量"].isna()
    price_missing = df["単価"].isna()
    product_missing = df["商品名"].isna()

    quantity_out_of_range = quantity_numeric == 0
    price_out_of_range = price_numeric <= 0

    abnormal_mask = (
        quantity_invalid | price_invalid |
        quantity_missing | price_missing |
        product_missing | quantity_out_of_range |
        price_out_of_range
    )

    missing_values = df.isnull().sum()
    total_missing = missing_values.sum()

    return_mask = (quantity_numeric < 0) & (~abnormal_mask)

    df["売上金額"] = quantity_numeric * price_numeric
    df["異常理由"] = ""

    df.loc[quantity_missing, "異常理由"] += "数量の欠損;"
    df.loc[price_missing, "異常理由"] += "単価の欠損;"
    df.loc[product_missing, "異常理由"] += "商品名の欠損;"
    df.loc[quantity_invalid, "異常理由"] += "数量が数値ではない;"
    df.loc[price_invalid, "異常理由"] += "単価が数値ではない;"
    df.loc[quantity_out_of_range, "異常理由"] += "数量が0;"
    df.loc[price_out_of_range, "異常理由"] += "単価が0以下;"

    df["異常理由"] = df["異常理由"].str.rstrip(";")

    abnormal_data = df[abnormal_mask]
    normal_data = df[~abnormal_mask & ~return_mask]
    return_data = df[return_mask]

    return df, abnormal_data, normal_data, return_data, missing_values, total_missing

def calculate_sales(normal_data):
    total_sales = normal_data["売上金額"].sum()
    sales_by_product = normal_data.groupby("商品名")["売上金額"].sum()
    sales_by_product = sales_by_product.sort_values(ascending=False)
    return total_sales, sales_by_product

def create_summary(file_count, df, normal_data, abnormal_data, return_data, total_sales):
    summary = pd.DataFrame({
        "項目": ["処理ファイル数", "総データ件数",
                "正常データ件数", "異常データ件数",
                "返品候補件数", "正常売上金額"],
        "結果": [file_count, len(df), len(normal_data),
                len(abnormal_data), len(return_data),
                total_sales]
    })
    return summary

data_dir = Path("data")
required_columns = ["商品名", "数量", "単価"]

df, file_count = load_excel_data(data_dir, required_columns)

df, abnormal_data, normal_data, return_data, missing_values, total_missing = validate_data(df)

if abnormal_data.empty:
    print("異常データはありません。")
else:
    print("異常データが見つかりました。")
    print(abnormal_data)

if return_data.empty:
    print("返品候補データはありません。")
else:
    print("返品候補データが見つかりました。")
    print(return_data)

if total_missing == 0:
    print("==== 欠損値チェック ====")
    print("欠損値はありません。")
else :
    print("==== 欠損値チェック ====")
    print("欠損値が見つかりました。")
    for missing, values in missing_values.items():
        if values>0:
            print(f"{missing}: {values}件")

total_sales, sales_by_product = calculate_sales(normal_data)

print("==== 商品別売上集計 ====")

for product, sales in sales_by_product.items():
    print(f"{product}: {sales:,}円")

print("==== 総売上金額 ====")
print(f"{total_sales:,}円")

# 処理サマリー
summary = create_summary(file_count, df, normal_data, abnormal_data, return_data, total_sales)

#レポート生成
output_path = generate_output_path(Path("output"))

sales_report = sales_by_product.reset_index()
with pd.ExcelWriter(output_path,engine="openpyxl")as writer:
    sales_report.to_excel(writer,sheet_name="売上集計",index=False)
    abnormal_data.to_excel(writer,sheet_name="異常データ",index=False)
    return_data.to_excel(writer,sheet_name="返品候補",index=False)
    summary.to_excel(writer,sheet_name="処理サマリー",index=False)

wb=load_workbook(output_path)
for ws in wb.worksheets:
    for column in ws.columns:
        if column[0].value == "販売日":
            for cell in column[1:]:
                cell.number_format = "yyyy-mm-dd"
        elif column[0].value in ("単価", "売上金額"):
            for cell in column[1:]:
                cell.number_format = "#,##0.00"

ws = wb["処理サマリー"]
for row in ws.rows:
    if row[0].value == "正常売上金額":
        row[1].number_format = "#,##0.00"

for ws in wb.worksheets:
    print(ws.title)

    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter

        for cell in column:
            if cell.value is not None:
                if cell.number_format == "#,##0.00" and isinstance(cell.value,(int,float)):
                    display_text = f"{cell.value:,.2f}"
                else:
                    display_text = str(cell.value)
                
                length = 0
                for char in display_text:
                    if unicodedata.east_asian_width(char) in ("W", "F"):
                        length += 2
                    else:
                        length += 1

                if length > max_length:
                    max_length = length

        ws.column_dimensions[column_letter].width = max_length + 2

# グラフ
ws = wb["売上集計"]
if ws.max_row>1:
    categories = Reference(
        ws,
        min_col=1,
        max_col=1,
        min_row=2,
        max_row=ws.max_row
    )

    data = Reference(
        ws,
        min_col=2,
        max_col=2,
        min_row=1,
        max_row=ws.max_row
    )
    chart = BarChart()
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)

    chart.title = "商品別売上金額（円）"
    chart.title.overlay = False
    chart.x_axis.title = None
    chart.y_axis.title = None
    chart.legend = None

    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.width = 20
    chart.height = 12
    ws.add_chart(chart, "D2")
wb.save(output_path)
print(f"レポートを保存しました：{output_path}")
