import pandas as pd

# 1. lode Excel file
file_name = 'sales_report.XLSX'

try:
    print("⏳ 正在讀取 Excel 檔案並啟動數據分析...")

    # 2. loading content, set up header
    df = pd.read_excel(file_name, header=4)
    print("📋 檔案裡的欄位名稱有：", df.columns.tolist())

    # 3. Date loading and period select

    df = df[df['日期'].astype(str).str.contains(r'\d', na=False)]

    df['日期'] = pd.to_datetime(df['日期'], errors='coerce')

    df = df.dropna(subset=['日期'])

    df['年份'] = df['日期'].dt.year

    # ========================================================
    print("\n--- 📅 設定你要比較的年份區間 ---")
    start_year_input = input("\n請輸入【起始年份】：")
    end_year_input = input("\n請輸入【結束年份】：")

    filtered_df = df.copy()  # 🛡️ 照樣先啟動影分身，保護最原始的 df

    if start_year_input:
        filtered_df = filtered_df[filtered_df['年份'] >= int(start_year_input)]

    if end_year_input:
        filtered_df = filtered_df[filtered_df['年份'] <= int(end_year_input)]
    # ========================================================

    # 4. select report
    print("\n=== 📊 歷年報表智慧分析系統 ===")
    print("1. 依【客戶名稱】查歷年客戶銷貨比較表")
    print("2. 依【油品名稱】查歷年產品客戶銷售比較表")
    print("3. 全公司【所有客戶+所有產品】歷年比較表")
    choice_report = input("👉 請選擇你想產出的報表型態 (輸入 1 或 2 或 3)：")

    filtered_df = df.copy()

    if choice_report == '1':
        keyword = input("\n請輸入客戶名稱：")
        filtered_df = filtered_df[filtered_df['客戶簡稱'].str.contains(keyword, case=False, na=False)]
        target_index = ['客戶簡稱', '品名']
        report_name = '客戶產品比較'

    elif choice_report == '2':
        keyword = input("\n請輸入油品關鍵字（直接按 Enter 代表不限制）：")
        if keyword:
            filtered_df = filtered_df[filtered_df['品名'].str.contains(keyword, case=False, na=False)]
        target_index = ['品名', '客戶簡稱']
        report_name = '產品銷售比較'

    else:
        target_index = ['客戶簡稱', '品名', '規格']
        report_name = '客戶產品與規格比較'

    # ========================================================
    # select the content of the report by amount or by quantity
    print("\n------------------------------------")
    print("你想在報表裡看到什麼數據？")
    print("A. 只看【銷貨數量】(桶數)")
    print("B. 只看【銷貨金額】(新台幣)")
    print("C. 【數量 + 金額】我全都要看")
    choice_value = input("👉 請選擇你想看的數據 (輸入 A、B 或 C)：")

    if choice_value == 'A':
        target_values = '銷貨數量'
        value_name = '銷貨量'
    elif choice_value == 'B':
        target_values = '本幣銷貨金額'
        value_name = '銷貨額'
    else:
        target_values = ['銷貨數量', '本幣銷貨金額']
        value_name = '銷貨量與銷貨額'

    output_file = f'{report_name}_{value_name}_跨年度對比表.xlsx'
    # ========================================================


    # 5. 製作多年比較表
    yearly_comparison = filtered_df.pivot_table(
        index=target_index,
        columns='年份',
        values=target_values,
        aggfunc='sum',
        fill_value=0
    )


    available_years = filtered_df['年份'].unique()

    if len(available_years) > 0:
        latest_year = max(available_years)


        if choice_value == 'A':
            yearly_comparison = yearly_comparison.sort_values(by=latest_year, ascending=False)

        elif choice_value == 'B':
            yearly_comparison = yearly_comparison.sort_values(by=latest_year, ascending=False)

        elif choice_value == 'C':
            yearly_comparison = yearly_comparison.reorder_levels(['年份', None], axis=1)

            yearly_comparison = yearly_comparison.sort_index(axis=1, level='年份')


            if (latest_year, '本幣銷貨金額') in yearly_comparison.columns:
                yearly_comparison = yearly_comparison.sort_values(by=(latest_year, '本幣銷貨金額'), ascending=False)

        print(f"📈 依據【 {latest_year} 年 】的金額由大到小排序！")
    # ========================================================

    yearly_comparison.to_excel(output_file)

    print("-" * 50)
    print(f"🎉 恭喜！客製化報表已完美生成！")
    print(f"👉 【 {output_file} 】")
    print("-" * 50)

except FileNotFoundError:
    print(f"❌ 錯誤：在資料夾中找不到檔案 [{file_name}]，請檢查檔名是否正確。")
except Exception as e:
    print(f"❌ 執行時發生錯誤：{e}")