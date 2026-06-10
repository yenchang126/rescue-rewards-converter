#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
緊急救護獎勵申請表轉換程式
將系統下載的救護紀錄 Excel 檔案轉換為獎勵申請表格式
"""

import pandas as pd
import xlwt
import sys
from datetime import datetime


def convert_to_minguo_date(date_str):
    """將西元日期轉換為民國年格式 (114年01月01日)"""
    if pd.isna(date_str):
        return ""

    # 解析日期字串
    if isinstance(date_str, str):
        # 格式: 2025/09/01 03:20:22
        date_part = date_str.split()[0]
        year, month, day = date_part.split('/')
    else:
        # 如果是 datetime 物件
        year = date_str.year
        month = date_str.month
        day = date_str.day

    # 轉換為民國年
    minguo_year = int(year) - 1911
    return f"{minguo_year}年{int(month):02d}月{int(day):02d}日"


def get_date_for_filename(date_str):
    """從日期字串取得檔名用的 MM.DD 格式"""
    if isinstance(date_str, str):
        date_part = date_str.split()[0]
        year, month, day = date_part.split('/')
    else:
        month = date_str.month
        day = date_str.day

    return f"{int(month):02d}.{int(day):02d}"


def main():
    print("=" * 50)
    print("  緊急救護獎勵申請表轉換程式")
    print("=" * 50)
    print()

    # 步驟 1: 取得使用者輸入
    applicant_name = input("請輸入申請人姓名: ").strip()
    if not applicant_name:
        print("錯誤: 申請人姓名不可為空")
        sys.exit(1)

    unit = input("請輸入出勤單位: ").strip()
    if not unit:
        print("錯誤: 出勤單位不可為空")
        sys.exit(1)

    input_file = input("請輸入原始檔案路徑: ").strip()
    if not input_file:
        print("錯誤: 檔案路徑不可為空")
        sys.exit(1)

    print()
    print("正在讀取檔案...")

    # 步驟 2: 讀取原始檔案
    try:
        # 將案件編號欄位讀取為字串，避免數字精度問題
        df = pd.read_excel(input_file, header=0, dtype={'案件編號': str})
    except FileNotFoundError:
        print(f"錯誤: 找不到檔案 '{input_file}'")
        sys.exit(1)
    except Exception as e:
        print(f"錯誤: 無法讀取檔案 - {e}")
        sys.exit(1)

    print(f"讀取完成，共 {len(df)} 筆記錄")
    print()

    # 步驟 3: 篩選包含申請人的記錄
    # 自動偵測 EMT 欄位格式（新格式：EMT姓名1-6；舊格式：EMT1-6）
    if 'EMT姓名1' in df.columns:
        emt_name_cols = ['EMT姓名1', 'EMT姓名2', 'EMT姓名3', 'EMT姓名4', 'EMT姓名5', 'EMT姓名6']
        emt_pairs = [('EMT姓名1', 'EMT姓名2'), ('EMT姓名3', 'EMT姓名4'), ('EMT姓名5', 'EMT姓名6')]
        emt_priority_order = ['EMT姓名2', 'EMT姓名1', 'EMT姓名4', 'EMT姓名3', 'EMT姓名6', 'EMT姓名5']
    else:
        emt_name_cols = ['EMT1', 'EMT2', 'EMT3', 'EMT4', 'EMT5', 'EMT6']
        emt_pairs = [('EMT1', 'EMT2'), ('EMT3', 'EMT4'), ('EMT5', 'EMT6')]
        emt_priority_order = ['EMT2', 'EMT1', 'EMT4', 'EMT3', 'EMT6', 'EMT5']

    mask = pd.Series([False] * len(df))
    for col in emt_name_cols:
        if col in df.columns:
            mask = mask | df[col].astype(str).str.contains(applicant_name, na=False)
    filtered_df = df[mask].copy()

    if len(filtered_df) == 0:
        print(f"錯誤: 找不到包含「{applicant_name}」的救護記錄")
        sys.exit(1)

    # 排除精神異常案件（精神異常有另外的申請機制）
    mental_df = pd.DataFrame()
    if '案件細項' in filtered_df.columns:
        mental_df = filtered_df[filtered_df['案件細項'] == '精神異常'].copy()
        filtered_df = filtered_df[filtered_df['案件細項'] != '精神異常'].copy()

    # 依案發日期排序
    filtered_df = filtered_df.sort_values('案發日期').reset_index(drop=True)

    original_count = len(filtered_df)

    # 步驟 4: 重複案件去重（同地點 + 同日期時間）
    dup_cols = ['案發日期', '發生地點', '發生地點座標 - 緯度', '發生地點座標 - 經度']
    deduped_df = filtered_df.drop_duplicates(subset=dup_cols, keep='first').reset_index(drop=True)

    duplicate_count = original_count - len(deduped_df)
    deduped_count = len(deduped_df)

    # 如果超過 60 件，記錄第 61 件的日期供日後參考
    next_case_date = None
    if deduped_count > 60:
        next_case_date = deduped_df.iloc[60]['案發日期']
        # 只保留前 60 件
        deduped_df = deduped_df.head(60).reset_index(drop=True)

    final_count = len(deduped_df)

    # 步驟 5: 件數檢查與提醒
    print("=" * 50)
    print("📊 件數統計報告")
    print("=" * 50)
    print(f"原始筆數:     {original_count:>5} 筆")
    print(f"重複案件:     {duplicate_count:>5} 筆")
    print(f"去重後筆數:   {deduped_count:>5} 筆")
    print(f"輸出件數:     {final_count:>5} 筆")
    print("-" * 50)

    diff = deduped_count - 60
    if diff >= 0:
        print(f"✅ 足夠申請嘉獎兩次 (需 60 件)，超過 {diff} 件")
        if next_case_date:
            next_date_minguo = convert_to_minguo_date(next_case_date)
            print(f"📅 下次申請起始日期: {next_case_date} ({next_date_minguo})")
    else:
        print(f"⚠️  不足申請嘉獎兩次 (需 60 件)，還差 {abs(diff)} 件")

    print("=" * 50)

    # 步驟 5.5: 顯示精神異常案件提示（已在前面過濾出來）
    if len(mental_df) > 0:
        print()
        print("=" * 50)
        print("🧠 精神異常案件提示（已從申請表排除）")
        print("=" * 50)
        print(f"⚠️  發現 {len(mental_df)} 筆精神異常案件！")
        print("    精神異常案件滿 2 件即可額外申請嘉獎，請另行處理。")
        print("-" * 50)
        for idx, row in mental_df.iterrows():
            location = str(row['發生地點'])[:35]
            print(f"  - {row['案件編號']} | {row['案發日期']} | {location}...")
        print("=" * 50)

    print()

    # 步驟 6: 準備輸出資料
    # 取得日期範圍
    first_date = deduped_df['案發日期'].iloc[0]
    last_date = deduped_df['案發日期'].iloc[-1]

    first_date_minguo = convert_to_minguo_date(first_date)
    last_date_minguo = convert_to_minguo_date(last_date)

    # 步驟 7: 產生輸出檔案
    # 取得最後日期作為檔名
    date_for_filename = get_date_for_filename(last_date)

    # 取得民國年
    if isinstance(last_date, str):
        year = int(last_date.split('/')[0])
    else:
        year = last_date.year
    minguo_year = year - 1911

    output_filename = f"{minguo_year}.{date_for_filename}為民服務工作(緊急救護)獎勵申請表.xls"

    # 使用 xlwt 直接寫入（含格式設定）
    try:
        workbook = xlwt.Workbook(encoding='utf-8')
        sheet = workbook.add_sheet('救護案件列表')

        # ===== 定義樣式 =====
        # 標題樣式（置中、無框線）
        title_style = xlwt.XFStyle()
        title_style.alignment.horz = xlwt.Alignment.HORZ_CENTER
        title_style.alignment.vert = xlwt.Alignment.VERT_CENTER

        # 標頭左對齊樣式（無框線）
        header_left_style = xlwt.XFStyle()
        header_left_style.alignment.horz = xlwt.Alignment.HORZ_LEFT
        header_left_style.alignment.vert = xlwt.Alignment.VERT_CENTER

        # 欄位標題樣式（置中、有框線）
        col_header_style = xlwt.XFStyle()
        col_header_style.alignment.horz = xlwt.Alignment.HORZ_CENTER
        col_header_style.alignment.vert = xlwt.Alignment.VERT_CENTER
        col_header_style.borders.top = xlwt.Borders.THIN
        col_header_style.borders.bottom = xlwt.Borders.THIN
        col_header_style.borders.left = xlwt.Borders.THIN
        col_header_style.borders.right = xlwt.Borders.THIN

        # 資料樣式（一般對齊、有框線）
        data_style = xlwt.XFStyle()
        data_style.alignment.vert = xlwt.Alignment.VERT_CENTER
        data_style.borders.top = xlwt.Borders.THIN
        data_style.borders.bottom = xlwt.Borders.THIN
        data_style.borders.left = xlwt.Borders.THIN
        data_style.borders.right = xlwt.Borders.THIN

        # 資料樣式（置中、有框線）
        data_center_style = xlwt.XFStyle()
        data_center_style.alignment.horz = xlwt.Alignment.HORZ_CENTER
        data_center_style.alignment.vert = xlwt.Alignment.VERT_CENTER
        data_center_style.borders.top = xlwt.Borders.THIN
        data_center_style.borders.bottom = xlwt.Borders.THIN
        data_center_style.borders.left = xlwt.Borders.THIN
        data_center_style.borders.right = xlwt.Borders.THIN

        # ===== 設定欄寬 =====
        col_widths = [938, 5333, 4181, 3584, 3754, 8320, 2730, 2730, 2432]
        for i, width in enumerate(col_widths):
            sheet.col(i).width = width

        # ===== 寫入標頭區域 =====
        # 第 0 列：標題（合併儲存格）
        sheet.write_merge(0, 0, 1, 8, '屏東縣消防局緊急救護案件列表', title_style)
        sheet.row(0).height_mismatch = True
        sheet.row(0).height = 600

        # 第 1 列：申請人資訊
        sheet.write_merge(1, 1, 0, 1, f'申請人姓名:{applicant_name}', header_left_style)
        sheet.write(1, 2, '敘獎額度', header_left_style)
        sheet.write(1, 3, '嘉獎二次', header_left_style)
        sheet.write(1, 4, '申請人核章', header_left_style)
        sheet.write_merge(1, 1, 6, 8, '主管核章：', header_left_style)
        sheet.row(1).height_mismatch = True
        sheet.row(1).height = 600

        # 第 2 列：出勤單位、日期
        sheet.write_merge(2, 2, 3, 4, f'出勤單位:{unit}', header_left_style)
        sheet.write_merge(2, 2, 5, 8, f'日期:{first_date_minguo} 至 {last_date_minguo}', header_left_style)
        sheet.row(2).height_mismatch = True
        sheet.row(2).height = 320

        # 第 3 列：欄位標題
        col_headers = ['編號', '案號', '日期', '出勤單位', '救護技術員', '發生地點', '送往醫院', '簽核人員', '救護狀態']
        for col_idx, header in enumerate(col_headers):
            sheet.write(3, col_idx, header, col_header_style)
        sheet.row(3).height_mismatch = True
        sheet.row(3).height = 680

        # ===== 寫入資料列 =====
        for row_idx, row in deduped_df.iterrows():
            excel_row = row_idx + 4

            # 依 EMT 分組找出申請人所在的組別
            emt_combined = ''
            applicant_partner = ''

            # 先收集所有 EMT 值
            all_emts = []
            for col in emt_priority_order:
                if col in row.index and pd.notna(row[col]):
                    val = str(row[col]).strip()
                    if val and val != 'nan':
                        all_emts.append(val)

            for emt_a, emt_b in emt_pairs:
                val_a = str(row[emt_a]).strip() if emt_a in row.index and pd.notna(row[emt_a]) else ''
                val_b = str(row[emt_b]).strip() if emt_b in row.index and pd.notna(row[emt_b]) else ''

                if applicant_name in [val_a, val_b]:
                    # 找到申請人所在的組別，申請人放前面
                    if val_a == applicant_name:
                        applicant_partner = val_b
                    else:
                        applicant_partner = val_a

                    # 如果配對夥伴是空的，從其他 EMT 找人配對（優先 EMT2）
                    if not applicant_partner:
                        for emt in all_emts:
                            if emt != applicant_name:
                                applicant_partner = emt
                                break

                    emt_combined = f"{applicant_name} {applicant_partner}".strip()
                    break

            # 如果都沒找到，使用第一組 EMT 欄位
            if not emt_combined:
                col_a, col_b = emt_pairs[0]
                val_1 = str(row[col_a]).strip() if col_a in row.index and pd.notna(row[col_a]) else ''
                val_2 = str(row[col_b]).strip() if col_b in row.index and pd.notna(row[col_b]) else ''
                emt_combined = f"{val_1} {val_2}".strip()

            # 寫入各欄位
            sheet.write(excel_row, 0, row_idx + 1, data_style)
            sheet.write(excel_row, 1, row['案件編號'], data_style)
            sheet.write(excel_row, 2, row['案發日期'], data_style)
            sheet.write(excel_row, 3, row['出勤單位'], data_center_style)
            sheet.write(excel_row, 4, emt_combined, data_style)
            sheet.write(excel_row, 5, row['發生地點'], data_style)
            sheet.write(excel_row, 6, row['送往醫院'], data_style)
            sheet.write(excel_row, 7, applicant_name, data_center_style)
            sheet.write(excel_row, 8, '已結案', data_center_style)

            sheet.row(excel_row).height_mismatch = True
            sheet.row(excel_row).height = 340

        workbook.save(output_filename)
        print(f"✅ 申請表已產生: {output_filename}")
        if deduped_count > 60:
            print(f"   已輸出前 60 筆救護記錄（共有 {deduped_count} 筆符合條件）")
        else:
            print(f"   共 {final_count} 筆救護記錄")
    except Exception as e:
        print(f"錯誤: 無法儲存檔案 - {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
