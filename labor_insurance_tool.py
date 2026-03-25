"""
勞健退核對工具
==============
使用方式：
  python labor_insurance_tool.py --project 中科行政 --health 健保.docx --labor 勞保.xls --pension 勞退.txt --output 輸出資料夾

輸入檔案說明：
  --health   : 該專案的健保docx（政府系統匯出，用來確認此專案人員名單）
  --labor    : 全公司勞保XLS（政府系統匯出，詠馳等四間公司各一份）
  --pension  : 全公司勞退TXT（政府系統匯出）
  --output   : 輸出資料夾路徑（預設為當前目錄）

輸出：
  {專案名稱}_{年月}_勞健退核對表.xlsx
"""

import argparse
import re
import sys
from pathlib import Path

import pandas as pd
from docx import Document
from openpyxl.styles import Font, PatternFill, Alignment


# ──────────────────────────────────────────────
# 1. 解析健保 docx → 取得本專案主被保險人名單
# ──────────────────────────────────────────────
def parse_health_insurance(docx_path: str) -> pd.DataFrame:
    """
    讀取健保明細docx，只保留身分別=2（本人，需計雇主負擔）的行。
    眷屬行（無身分別2）只顯示在報表裡但不計入薪資。

    回傳欄位：姓名、身分證、健保投保薪資、健保自付、健保單位負擔
    """
    doc = Document(docx_path)
    members = []
    current_wage = None

    for p in doc.paragraphs:
        line = p.text

        # 行首金額 = 本人的投保薪資
        wage_match = re.match(r'^([\d,]+)\s+', line)
        if wage_match:
            current_wage = wage_match.group(1).replace(',', '')

        id_match = re.search(r'([A-Z]\d{9})', line)
        if not id_match:
            continue

        id_no = id_match.group(1)
        before_id = line[:id_match.start()].strip()
        name = before_id.split()[-1] if before_id.split() else ''
        after_id = line[id_match.end():]

        # 身分別=2 才是本人
        if not re.search(r'\s+2\s+', after_id[:20]):
            continue

        # 過濾出生日期(7碼)和身分別數字'2'，取自付和單位負擔
        nums = [n for n in re.findall(r'[\d,]+', after_id)
                if not re.match(r'^\d{7}$', n) and n != '2']

        if len(nums) >= 2:
            members.append({
                '姓名': name,
                '身分證': id_no,
                '健保投保薪資': int(current_wage) if current_wage else 0,
                '健保自付': int(nums[0].replace(',', '')),
                '健保單位負擔': int(nums[1].replace(',', '')),
            })

    df = pd.DataFrame(members)
    print(f"  健保：解析到主被保險人 {len(df)} 人")
    return df


# ──────────────────────────────────────────────
# 2. 解析全公司勞保 XLS → 篩出本專案人員
# ──────────────────────────────────────────────
def parse_labor_insurance(xls_path: str, project_ids: set) -> pd.DataFrame:
    """
    讀取全公司勞保XLS（政府系統匯出格式），
    用身分證號篩出屬於本專案的人員。

    注意：月底退保的人可能不出現在此XLS中（系統已移除），
    需手動確認並補入。
    """
    df_all = pd.read_excel(xls_path, engine='xlrd', header=None)
    df_all = df_all.iloc[5:].copy()  # 前5行是表頭

    # 欄位數判斷（含性別欄或不含）
    if df_all.shape[1] >= 13:
        df_all.columns = ['序號', '姓名', '身分證', '出生', '勞保薪資', '災保薪資',
                          '異動別', '異動日期', '特殊身分別', '勞保自付', '勞保單位負擔',
                          '墊償薪資', '性別']
    else:
        df_all.columns = ['序號', '姓名', '身分證', '出生', '勞保薪資', '災保薪資',
                          '異動別', '異動日期', '特殊身分別', '勞保自付', '勞保單位負擔',
                          '墊償薪資']

    df_all['身分證'] = df_all['身分證'].astype(str).str.strip()
    df = df_all[df_all['身分證'].isin(project_ids)][
        ['身分證', '勞保薪資', '勞保自付', '勞保單位負擔', '墊償薪資']
    ].copy()

    missing = project_ids - set(df['身分證'].tolist())
    if missing:
        print(f"  勞保：命中 {len(df)} 人，以下人員未在XLS中找到（需確認）：{missing}")
    else:
        print(f"  勞保：命中 {len(df)} 人")

    return df


# ──────────────────────────────────────────────
# 3. 解析全公司勞退 TXT → 篩出本專案人員
# ──────────────────────────────────────────────
def parse_labor_pension(txt_path: str, project_ids: set) -> pd.DataFrame:
    """
    讀取全公司勞退TXT（逗號分隔格式），
    用身分證號篩出本專案，並加總同一人的多筆記錄
    （含追溯調整負數，直接加總即為實際應繳金額）。

    TXT欄位順序：
    0=投保單位前段, 1=G, 2=年月, 3=序號, 4=姓名, 5=身分別,
    6=身分證, 7=月提繳工資, 8=提繳率, 9=勞退金額,
    10=資料月份, 11=備註代碼, 12=異動日期, 13=提繳狀況
    """
    for encoding in ['utf-8', 'big5', 'cp950']:
        try:
            with open(txt_path, encoding=encoding) as f:
                lines = f.readlines()
            break
        except UnicodeDecodeError:
            continue

    records = []
    for line in lines:
        parts = [p.strip() for p in line.strip().split(',')]
        if len(parts) < 10:
            continue
        id_part = parts[6].strip()
        if not re.match(r'^[A-Z]\d{9}$', id_part):
            continue
        if id_part not in project_ids:
            continue
        try:
            amount = int(parts[9].strip())
        except ValueError:
            continue
        records.append({
            '身分證': id_part,
            '勞退提繳薪資': int(parts[7].strip()),
            '勞退雇主提繳': amount,
            '提繳狀況': parts[13].strip() if len(parts) > 13 else '',
        })

    if not records:
        print(f"  勞退：未找到本專案人員")
        return pd.DataFrame(columns=['身分證', '勞退提繳薪資', '勞退雇主提繳', '提繳狀況'])

    df = pd.DataFrame(records).groupby('身分證').agg(
        勞退提繳薪資=('勞退提繳薪資', 'first'),
        勞退雇主提繳=('勞退雇主提繳', 'sum'),
        提繳狀況=('提繳狀況', lambda x: '/'.join(x.unique()))
    ).reset_index()

    print(f"  勞退：命中 {len(df)} 人")
    return df


# ──────────────────────────────────────────────
# 4. 三表合併 + 輸出 Excel
# ──────────────────────────────────────────────
def merge_and_export(df_health, df_labor, df_pension,
                     project_name: str, year_month: str, output_dir: str):
    """
    三表以身分證號為key合併，輸出格式化Excel。
    紅色標記：有空值的行（需手動確認）。
    """
    df = df_health.merge(df_labor, on='身分證', how='left')
    df = df.merge(df_pension, on='身分證', how='left')

    df['員工自付合計'] = (
        df['健保自付'].fillna(0) + df['勞保自付'].fillna(0)
    ).astype(int)
    df['雇主負擔合計'] = (
        df['健保單位負擔'].fillna(0) +
        df['勞保單位負擔'].fillna(0) +
        df['勞退雇主提繳'].fillna(0)
    ).astype(int)

    cols = ['姓名', '身分證',
            '健保投保薪資', '健保自付', '健保單位負擔',
            '勞保薪資', '勞保自付', '勞保單位負擔', '墊償薪資',
            '勞退提繳薪資', '勞退雇主提繳', '提繳狀況',
            '員工自付合計', '雇主負擔合計']
    df_out = df[cols].copy()

    # 需確認的人員
    abnormal = df_out[
        df_out['勞保自付'].isna() |
        df_out['勞退雇主提繳'].isna() |
        df_out['健保單位負擔'].isna()
    ]
    if len(abnormal) > 0:
        print(f"\n  ⚠️  需手動確認（紅色標記）：")
        for _, row in abnormal.iterrows():
            print(f"     {row['姓名']} {row['身分證']}")

    # 輸出路徑
    Path(output_dir).mkdir(parents=True, exist_ok=True)
    output_path = str(Path(output_dir) / f"{project_name}_{year_month}_勞健退核對表.xlsx")

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        df_out.to_excel(writer, sheet_name='核對表', index=False, startrow=1)
        ws = writer.sheets['核對表']

        # 標題
        ws['A1'] = f"{project_name} {year_month} 勞健退核對表"
        ws['A1'].font = Font(bold=True, size=13)

        # 欄位標頭
        header_fill = PatternFill(fill_type='solid', fgColor='1F4E79')
        header_font = Font(color='FFFFFF', bold=True)
        for cell in ws[2]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center')

        # 異常行標紅
        red_fill = PatternFill(fill_type='solid', fgColor='FFCCCC')
        for i, row in df_out.iterrows():
            excel_row = i + 3
            if (pd.isna(row.get('勞保自付')) or
                    pd.isna(row.get('勞退雇主提繳')) or
                    pd.isna(row.get('健保單位負擔'))):
                for col_idx in range(1, len(cols) + 1):
                    ws.cell(row=excel_row, column=col_idx).fill = red_fill

        # 合計行
        total_row = len(df_out) + 3
        ws.cell(row=total_row, column=1, value='合計').font = Font(bold=True)
        total_cols_map = {
            '健保自付': 4, '健保單位負擔': 5,
            '勞保自付': 7, '勞保單位負擔': 8,
            '勞退雇主提繳': 11,
            '員工自付合計': 13, '雇主負擔合計': 14
        }
        total_fill = PatternFill(fill_type='solid', fgColor='D9E1F2')
        for col_name, col_idx in total_cols_map.items():
            val = df_out[col_name].sum()
            cell = ws.cell(row=total_row, column=col_idx, value=int(val))
            cell.font = Font(bold=True)
            cell.fill = total_fill

        # 欄寬
        ws.column_dimensions['A'].width = 10
        ws.column_dimensions['B'].width = 14
        for col in ['C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'M', 'N']:
            ws.column_dimensions[col].width = 12
        ws.column_dimensions['L'].width = 10

    print(f"\n  ✅ 輸出完成：{output_path}")
    print(f"\n  合計摘要：")
    print(f"    健保自付（員工）:  {int(df_out['健保自付'].sum()):>8,}")
    print(f"    健保單位負擔:      {int(df_out['健保單位負擔'].sum()):>8,}")
    print(f"    勞保自付（員工）:  {int(df_out['勞保自付'].sum()):>8,}")
    print(f"    勞保單位負擔:      {int(df_out['勞保單位負擔'].sum()):>8,}")
    print(f"    勞退雇主提繳:      {int(df_out['勞退雇主提繳'].sum()):>8,}")
    print(f"    {'─'*30}")
    print(f"    員工自付合計:      {int(df_out['員工自付合計'].sum()):>8,}")
    print(f"    雇主負擔合計:      {int(df_out['雇主負擔合計'].sum()):>8,}")

    return output_path


# ──────────────────────────────────────────────
# 主程式
# ──────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(description='勞健退核對工具')
    parser.add_argument('--project', required=True, help='專案名稱，例如：中科行政')
    parser.add_argument('--month', required=True, help='薪資年月，例如：11502')
    parser.add_argument('--health', required=True, help='該專案健保docx路徑')
    parser.add_argument('--labor', required=True, help='全公司勞保XLS路徑')
    parser.add_argument('--pension', required=True, help='全公司勞退TXT路徑')
    parser.add_argument('--output', default='.', help='輸出資料夾（預設當前目錄）')
    args = parser.parse_args()

    print(f"\n{'='*50}")
    print(f"專案：{args.project}  年月：{args.month}")
    print(f"{'='*50}")

    print("\n[1/4] 解析健保...")
    df_health = parse_health_insurance(args.health)
    if df_health.empty:
        print("  錯誤：健保檔案解析失敗，請確認檔案格式")
        sys.exit(1)
    project_ids = set(df_health['身分證'].tolist())

    print("\n[2/4] 解析勞保...")
    df_labor = parse_labor_insurance(args.labor, project_ids)

    print("\n[3/4] 解析勞退...")
    df_pension = parse_labor_pension(args.pension, project_ids)

    print("\n[4/4] 合併輸出...")
    merge_and_export(df_health, df_labor, df_pension,
                     args.project, args.month, args.output)


if __name__ == '__main__':
    main()
