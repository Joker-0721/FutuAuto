import pandas as pd
from futu import *

# 1. 建立行情上下文並獲取歷史 K 線數據
quote_ctx = OpenQuoteContext(host='127.0.0.1', port=11111)

# 獲取 從 2024年初 到現在 的日K線資料
# (請注意：Futu 的歷史資料存取可能受限於您的帳戶權限或歷史資料配額)
ret, data, page_req_key = quote_ctx.request_history_kline(
    'HK.09961', 
    start='2024-01-01', 
    end='2026-12-31', 
    max_count=1000
)

quote_ctx.close() # 關閉行情物件，保護連線數量

if ret == RET_OK:
    print(f"成功獲取 {len(data)} 筆歷史數據，開始執行 RSI 回測...")
    
    # 2. 準備 DataFrame 並計算 RSI
    df = data[['time_key', 'close']].copy()
    
    # 計算 14 日 RSI
    window_length = 14
    delta = df['close'].diff()
    
    # 分離出上漲和下跌
    gain = delta.where(delta > 0, 0.0)
    loss = -delta.where(delta < 0, 0.0)
    
    # 計算平均上漲和下跌 (使用簡單移動平均 SMA)
    avg_gain = gain.rolling(window=window_length, min_periods=window_length).mean()
    avg_loss = loss.rolling(window=window_length, min_periods=window_length).mean()
    
    # 防呆：避免除以零
    rs = avg_gain / avg_loss.replace(0, 0.0001)
    df['RSI'] = 100 - (100 / (1 + rs))
    
    # 3. 執行策略回測
    initial_capital = 100000.0  # 初始本金 10 萬美元
    capital = initial_capital
    position = 0                # 目前持股數量
    
    print(f"\n--- 模擬回測開始 (初始本金: ${initial_capital:,.2f}) ---")
    
    for index, row in df.iterrows():
        # 如果 RSI 還沒計算出來（前 13 天），跳過
        if pd.isna(row['RSI']):
            continue
            
        date = row['time_key'][:10] # 只取日期部分
        current_price = row['close']
        current_rsi = row['RSI']
        
        # 買入信號: RSI 低於 30 (超賣)，且目前全空倉
        if current_rsi < 30 and position == 0:
            position = capital // current_price # 全倉 All in
            capital -= position * current_price
            print(f"[{date}] 買入 {position:,.0f} 股 | 價格: ${current_price:.2f} | RSI: {current_rsi:.2f}")
            
        # 賣出信號: RSI 高於 70 (超買)，且有持倉
        elif current_rsi > 70 and position > 0:
            capital += position * current_price
            print(f"[{date}] 賣出 {position:,.0f} 股 | 價格: ${current_price:.2f} | RSI: {current_rsi:.2f}")
            position = 0 # 清空倉位
            
    # 4. 回測期末結算清倉
    if position > 0:
        final_price = df.iloc[-1]['close']
        capital += position * final_price
        print(f"\n[期末強制平倉] 賣出 {position:,.0f} 股 | 價格: {final_price:.2f}")
        position = 0
        
    # 計算報酬率
    profit_pct = (capital - initial_capital) / initial_capital * 100
    
    print(f"\n--- 回測結果 ---")
    print(f"期末資金: ${capital:,.2f}")
    print(f"總報酬率: {profit_pct:.2f}%")
else:
    print('獲取歷史 K 線失敗:', data)
