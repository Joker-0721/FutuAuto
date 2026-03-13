import pandas as pd
import os

# 自動偵測檔案位置 (支援當前目錄或 backtest_outputs 子目錄)
folder_path = 'backtest_outputs/'
files = {
    '績效總覽': 'turtle_backtest_summary.csv',
    '淨值曲線': 'turtle_equity_curve.csv',
    '月度收益': 'turtle_monthly_returns.csv',
    '交易明細': 'turtle_trade_details.csv'
}

# 檢查檔案路徑並修正
for key, file in files.items():
    if os.path.exists(f"{folder_path}{file}"):
        files[key] = f"{folder_path}{file}"
    elif not os.path.exists(file):
        print(f"❌ 找不到檔案: {file}，請確認檔案位置。")
        exit()

# 創建 Excel 寫入器
output_file = '海龜策略回測可視化報告_全圖表版.xlsx'
writer = pd.ExcelWriter(output_file, engine='xlsxwriter')
workbook  = writer.book

# ================= 1. 績效總覽與總圖表 =================
summary_df = pd.read_csv(files['績效總覽'])
summary_df.to_excel(writer, sheet_name='績效總覽', index=False)
summary_sheet = writer.sheets['績效總覽']
max_row = len(summary_df)

chart1 = workbook.add_chart({'type': 'column'})
chart1.add_series({
    'name':       '總回報率 (%)',
    'categories': ['績效總覽', 1, 1, max_row, 1], # B列: Name
    'values':     ['績效總覽', 1, 5, max_row, 5], # F列: Return(%)
    'data_labels': {'value': True, 'font': {'size': 8}},
})
chart1.set_title({'name': '各標的海龜策略回測總回報率對比'})
chart1.set_size({'width': 900, 'height': 400})
summary_sheet.insert_chart('M2', chart1)

# ================= 2. 淨值曲線 (每隻股票獨立圖表) =================
equity_df = pd.read_csv(files['淨值曲線'])
# 【關鍵步驟】按股票代碼與日期排序，確保 Excel 中的數據行是連續的
equity_df = equity_df.sort_values(by=['Code', 'Date']).reset_index(drop=True)
equity_df.to_excel(writer, sheet_name='淨值曲線', index=False)
equity_sheet = writer.sheets['淨值曲線']

# 初始化行數計算器
current_row = 1  # Excel 資料從第 2 行開始 (索引為 1，因為第 1 行是標題)
chart_pos_row = 2 # 第一個圖表放置的起始行位置

# 根據股票代碼進行分組並生成圖表
for code, group in equity_df.groupby('Code', sort=False):
    num_rows = len(group)
    start_row = current_row
    end_row = start_row + num_rows - 1
    stock_name = group['Name'].iloc[0]
    
    # 創建專屬折線圖
    chart = workbook.add_chart({'type': 'line'})
    chart.add_series({
        'name':       f'{stock_name} ({code})',
        'categories': ['淨值曲線', start_row, 0, end_row, 0], # A列: Date
        'values':     ['淨值曲線', start_row, 5, end_row, 5], # F列: Equity
        'line':       {'width': 1.2} # 設定線條粗細
    })
    
    chart.set_title({'name': f'{stock_name} ({code}) - 淨值走勢'})
    chart.set_x_axis({'name': '日期'})
    chart.set_y_axis({'name': '淨值 (HKD)'})
    chart.set_size({'width': 600, 'height': 300})
    chart.set_legend({'none': True}) # 隱藏圖例讓圖表更大
    
    # 插入圖表 (放在 J 列，並隨每隻股票往下排列)
    equity_sheet.insert_chart(f'J{chart_pos_row}', chart)
    
    # 更新行數指標，準備畫下一隻股票
    current_row += num_rows
    chart_pos_row += 16 # 每個圖表大約佔用 16 行的高度，往下隔開

# ================= 3. 其他數據原樣寫入 =================
monthly_df = pd.read_csv(files['月度收益'])
monthly_df.to_excel(writer, sheet_name='月度收益', index=False)

trades_df = pd.read_csv(files['交易明細'])
trades_df.to_excel(writer, sheet_name='交易明細', index=False)

writer.close()
print(f"✅ 全股票可視化 Excel 文件已生成：{output_file}")