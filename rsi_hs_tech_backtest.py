from pathlib import Path

import pandas as pd
import time
import math
from futu import *

# 用於輸出 Excel 報表
try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False


ENTRY_WINDOW = 20
EXIT_WINDOW = 10
N_WINDOW = 20
RISK_PER_TRADE = 0.01
ADD_UNIT_STEP = 0.5
STOP_LOSS_N = 2.0
MAX_UNITS = 4
PLATE_CODE_HSTECH = 'HK.800700'
INITIAL_CAPITAL = 100000.0
START_DATE = '2000-01-01'
END_DATE = '2026-12-31'
MAX_KLINE_COUNT = 1000
COMMISSION_RATE = 0.0003
MIN_COMMISSION = 3.0
SLIPPAGE_RATE = 0.001
OUTPUT_DIR = Path(__file__).resolve().parent / 'backtest_outputs'


def load_hstech_constituents(quote_ctx):
    ret, data = quote_ctx.get_plate_stock(PLATE_CODE_HSTECH)
    if ret != RET_OK or data.empty:
        raise RuntimeError(f'無法獲取恆生科技指數成分股: {data}')

    stocks = data[['code', 'stock_name']].drop_duplicates().sort_values('code')
    return list(stocks.itertuples(index=False, name=None))


def fetch_history_kline(quote_ctx, stock_code, start, end):
    frames = []
    page_req_key = None

    while True:
        ret, data, page_req_key = quote_ctx.request_history_kline(
            stock_code,
            start=start,
            end=end,
            max_count=MAX_KLINE_COUNT,
            page_req_key=page_req_key,
        )

        if ret != RET_OK:
            return ret, data

        if data.empty:
            break

        frames.append(data)
        if page_req_key is None:
            break

    if not frames:
        return RET_OK, pd.DataFrame()

    history = pd.concat(frames, ignore_index=True)
    history = history.drop_duplicates(subset=['time_key']).sort_values('time_key').reset_index(drop=True)
    return RET_OK, history


def prepare_turtle_indicators(dataframe):
    df = dataframe[['time_key', 'open', 'high', 'low', 'close']].copy()
    df['entry_high'] = df['high'].rolling(window=ENTRY_WINDOW).max().shift(1)
    df['exit_low'] = df['low'].rolling(window=EXIT_WINDOW).min().shift(1)
    prev_close = df['close'].shift(1)
    true_range = pd.concat(
        [
            df['high'] - df['low'],
            (df['high'] - prev_close).abs(),
            (df['low'] - prev_close).abs(),
        ],
        axis=1,
    ).max(axis=1)
    df['true_range'] = true_range
    df['n_value'] = true_range.ewm(alpha=1 / N_WINDOW, adjust=False).mean()
    return df


def calculate_fee(trade_value):
    return max(MIN_COMMISSION, trade_value * COMMISSION_RATE)


def fit_buy_shares(cash, desired_shares, fill_price):
    low = 0
    high = max(0, desired_shares)
    best = 0

    while low <= high:
        mid = (low + high) // 2
        trade_value = mid * fill_price
        total_cost = trade_value + calculate_fee(trade_value)
        if total_cost <= cash:
            best = mid
            low = mid + 1
        else:
            high = mid - 1

    return best


def calculate_unit_shares(equity, cash, current_price, n_value):
    if pd.isna(n_value) or n_value <= 0 or current_price <= 0:
        return 0

    risk_budget = equity * RISK_PER_TRADE
    shares_by_risk = int(risk_budget // n_value)
    fill_price = current_price * (1 + SLIPPAGE_RATE)
    desired_shares = max(0, shares_by_risk)
    return fit_buy_shares(cash, desired_shares, fill_price)


def execute_buy(cash, shares, current_price):
    fill_price = current_price * (1 + SLIPPAGE_RATE)
    trade_value = shares * fill_price
    fee = calculate_fee(trade_value)
    cash_after = cash - trade_value - fee
    return fill_price, trade_value, fee, cash_after


def execute_sell(cash, shares, current_price):
    fill_price = current_price * (1 - SLIPPAGE_RATE)
    trade_value = shares * fill_price
    fee = calculate_fee(trade_value)
    cash_after = cash + trade_value - fee
    return fill_price, trade_value, fee, cash_after


def compute_monthly_return_stats(equity_curve_df):
    if equity_curve_df.empty:
        return pd.DataFrame(), 0.0, 0.0

    curve = equity_curve_df.copy()
    curve['Date'] = pd.to_datetime(curve['Date'])
    curve['Month'] = curve['Date'].dt.to_period('M').astype(str)

    monthly_equity = (
        curve.sort_values(['Code', 'Date'])
        .groupby(['Code', 'Name', 'Month'], as_index=False)
        .tail(1)
        .sort_values(['Code', 'Date'])
        .reset_index(drop=True)
    )

    monthly_equity['MonthlyReturn(%)'] = (
        monthly_equity.groupby('Code')['Equity'].pct_change().fillna(0) * 100
    )

    per_stock = (
        monthly_equity.groupby(['Code', 'Name'], as_index=False)['MonthlyReturn(%)']
        .mean()
        .rename(columns={'MonthlyReturn(%)': 'AvgMonthlyReturn(%)'})
    )

    portfolio_monthly = (
        monthly_equity.groupby('Month', as_index=False)['MonthlyReturn(%)']
        .mean()
        .rename(columns={'MonthlyReturn(%)': 'PortfolioMonthlyReturn(%)'})
    )

    overall_avg_monthly_return = portfolio_monthly['PortfolioMonthlyReturn(%)'].mean()
    stock_avg_monthly_return = per_stock['AvgMonthlyReturn(%)'].mean()
    return monthly_equity, overall_avg_monthly_return, stock_avg_monthly_return


def calculate_max_drawdown(equity_curve_df):
    """計算最大回撤 (Maximum Drawdown)"""
    if equity_curve_df.empty or len(equity_curve_df) < 2:
        return 0.0

    curve = equity_curve_df.copy()
    curve['CumulativeMax'] = curve['Equity'].cummax()
    curve['Drawdown'] = (curve['Equity'] - curve['CumulativeMax']) / curve['CumulativeMax']
    max_drawdown = curve['Drawdown'].min() * 100  # 轉為百分比
    return max_drawdown


def calculate_sharpe_ratio(equity_curve_df, risk_free_rate=0.0):
    """計算年化夏普比率 (Annualized Sharpe Ratio)"""
    if equity_curve_df.empty or len(equity_curve_df) < 2:
        return 0.0

    curve = equity_curve_df.copy()
    curve['DailyReturn'] = curve['Equity'].pct_change().fillna(0)
    
    # 假設每天有一個交易日，年化252個交易日
    daily_returns = curve['DailyReturn']
    mean_return = daily_returns.mean()
    std_return = daily_returns.std()
    
    if std_return == 0:
        return 0.0
    
    # 年化夏普比率 = (平均日回報 - 無風險利率) / 日波幅 * sqrt(252)
    annualized_return = mean_return * 252
    annualized_std = std_return * math.sqrt(252)
    
    sharpe_ratio = (annualized_return - risk_free_rate) / annualized_std
    return sharpe_ratio


def calculate_annualized_return(equity_curve_df, initial_capital):
    """計算年化報酬率 (Annualized Return)"""
    if equity_curve_df.empty or len(equity_curve_df) < 2:
        return 0.0

    curve = equity_curve_df.copy()
    curve['Date'] = pd.to_datetime(curve['Date'])
    
    first_date = curve['Date'].min()
    last_date = curve['Date'].max()
    
    # 計算投資天數
    days = (last_date - first_date).days
    if days <= 0:
        return 0.0
    
    final_equity = curve['Equity'].iloc[-1]
    total_return = (final_equity - initial_capital) / initial_capital
    
    # 年化報酬率 = (1 + 總報酬)^(365/天數) - 1
    years = days / 365.0
    annualized_return = (1 + total_return) ** (1 / years) - 1
    return annualized_return * 100  # 轉為百分比


def generate_excel_report(result_df, equity_curve_df, trade_details_df, monthly_equity_df,
                          portfolio_max_dd, portfolio_sharpe, portfolio_ann_ret,
                          portfolio_avg_monthly_return, stock_avg_monthly_return, output_path):
    """生成 Excel 總報表"""
    if not EXCEL_AVAILABLE:
        print(">> 警告: openpyxl 未安裝，無法生成 Excel 報表")
        return None

    wb = openpyxl.Workbook()
    
    # 定義樣式
    header_font = Font(bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    header_alignment = Alignment(horizontal='center', vertical='center')
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    green_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
    red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    
    # ===== 工作表 1: 總結 Summary =====
    ws_summary = wb.active
    ws_summary.title = '總結 Summary'
    
    # 標題
    ws_summary.merge_cells('A1:K1')
    ws_summary['A1'] = '恆生科技指數成分股海龜策略回測總結'
    ws_summary['A1'].font = Font(bold=True, size=14)
    ws_summary['A1'].alignment = Alignment(horizontal='center')
    
    # 策略整體指標
    ws_summary['A3'] = '策略整體指標'
    ws_summary['A3'].font = Font(bold=True, size=12)
    
    summary_data = [
        ['所有股票平均報酬率', f"{result_df['Return(%)'].mean():.2f}%"],
        ['每檔股票平均月回報', f"{stock_avg_monthly_return:.2f}%"],
        ['策略整體平均月回報', f"{portfolio_avg_monthly_return:.2f}%"],
        ['策略勝率 (正報酬比例)', f"{(result_df['Return(%)'] > 0).mean() * 100:.0f}%"],
        ['策略組合最大回撤', f"{portfolio_max_dd:.2f}%"],
        ['策略組合計普比率', f"{portfolio_sharpe:.2f}"],
        ['策略組合年化報酬率', f"{portfolio_ann_ret:.2f}%"],
    ]
    
    for idx, (label, value) in enumerate(summary_data, start=4):
        ws_summary[f'A{idx}'] = label
        ws_summary[f'B{idx}'] = value
        ws_summary[f'A{idx}'].font = Font(bold=True)
    
    # 個股明細表標題
    ws_summary['A13'] = '個股回測明細'
    ws_summary['A13'].font = Font(bold=True, size=12)
    
    # 寫入個股數據
    headers = ['代碼', '名稱', '突破次數', '加碼次數', '交易次數', '報酬率(%)', '最終資金', 
               '月均報酬(%)', '最大回撤(%)', '夏普比率', '年化報酬率(%)']
    
    for col_idx, header in enumerate(headers, start=1):
        cell = ws_summary.cell(row=14, column=col_idx)
        cell.value = header
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = border
    
    for row_idx, row in result_df.iterrows():
        for col_idx, col in enumerate(result_df.columns):
            cell = ws_summary.cell(row=15+row_idx, column=col_idx+1)
            cell.value = row[col]
            cell.border = border
            # 報酬率為負時標紅
            if col == 'Return(%)' and row[col] < 0:
                cell.fill = red_fill
            elif col == 'Return(%)' and row[col] > 0:
                cell.fill = green_fill
    
    # 調整欄寬
    ws_summary.column_dimensions['A'].width = 12
    ws_summary.column_dimensions['B'].width = 12
    for col in ['C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K']:
        ws_summary.column_dimensions[col].width = 12
    
    # ===== 工作表 2: 交易明細 Trade Details =====
    ws_trades = wb.create_sheet('交易明細 Trade Details')
    
    trade_headers = ['代碼', '名稱', '日期', '動作', '股數', '信號價格', '成交價格', 
                     '交易金額', '手續費', '成交後現金', '成交後部位', '成交後權益']
    
    for col_idx, header in enumerate(trade_headers, start=1):
        cell = ws_trades.cell(row=1, column=col_idx)
        cell.value = header
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = border
    
    for row_idx, row in trade_details_df.iterrows():
        for col_idx, col in enumerate(trade_details_df.columns):
            cell = ws_trades.cell(row=2+row_idx, column=col_idx+1)
            cell.value = row[col]
            cell.border = border
    
    # 調整欄寬
    ws_trades.column_dimensions['A'].width = 10
    ws_trades.column_dimensions['B'].width = 10
    ws_trades.column_dimensions['C'].width = 12
    ws_trades.column_dimensions['D'].width = 8
    for col in ['E', 'F', 'G', 'H', 'I', 'J', 'K', 'L']:
        ws_trades.column_dimensions[col].width = 12
    
    # ===== 工作表 3: 資金曲線 Equity Curve =====
    ws_equity = wb.create_sheet('資金曲線 Equity Curve')
    
    equity_headers = ['代碼', '名稱', '日期', '收盤價', '現金', '持股數', '市值', '權益']
    
    for col_idx, header in enumerate(equity_headers, start=1):
        cell = ws_equity.cell(row=1, column=col_idx)
        cell.value = header
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = border
    
    # 由於數據量大，只取每天的最後一筆記錄
    equity_curve_df_sorted = equity_curve_df.sort_values(['Code', 'Date'])
    equity_daily = equity_curve_df_sorted.groupby(['Code', 'Date']).tail(1)
    
    for row_idx, row in equity_daily.iterrows():
        for col_idx, col in enumerate(equity_daily.columns):
            cell = ws_equity.cell(row=2+row_idx, column=col_idx+1)
            cell.value = row[col]
            cell.border = border
    
    # 調整欄寬
    ws_equity.column_dimensions['A'].width = 10
    ws_equity.column_dimensions['B'].width = 10
    ws_equity.column_dimensions['C'].width = 12
    for col in ['D', 'E', 'F', 'G', 'H']:
        ws_equity.column_dimensions[col].width = 12
    
    # ===== 工作表 4: 月回報 Monthly Returns =====
    ws_monthly = wb.create_sheet('月回報 Monthly Returns')
    
    monthly_headers = ['代碼', '名稱', '月份', '月底權益', '月報酬率(%)']
    
    for col_idx, header in enumerate(monthly_headers, start=1):
        cell = ws_monthly.cell(row=1, column=col_idx)
        cell.value = header
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = border
    
    for row_idx, row in monthly_equity_df.iterrows():
        for col_idx, col in enumerate(monthly_equity_df.columns):
            cell = ws_monthly.cell(row=2+row_idx, column=col_idx+1)
            cell.value = row[col]
            cell.border = border
            # 月報酬為負時標紅
            if col == 'MonthlyReturn(%)':
                if row[col] < 0:
                    cell.fill = red_fill
                elif row[col] > 0:
                    cell.fill = green_fill
    
    # 調整欄寬
    ws_monthly.column_dimensions['A'].width = 10
    ws_monthly.column_dimensions['B'].width = 10
    ws_monthly.column_dimensions['C'].width = 10
    ws_monthly.column_dimensions['D'].width = 14
    ws_monthly.column_dimensions['E'].width = 14
    
    # 保存文件
    wb.save(output_path)
    return output_path


def backtest_turtle_strategy(dataframe, initial_capital):
    cash = initial_capital
    position_shares = 0
    trade_count = 0
    breakout_count = 0
    add_count = 0
    unit_count = 0
    next_add_price = None
    stop_price = None
    trade_details = []
    equity_curve = []

    for _, row in dataframe.iterrows():
        if pd.isna(row['entry_high']) or pd.isna(row['exit_low']) or pd.isna(row['n_value']):
            continue

        trade_date = row['time_key'][:10]
        current_price = row['close']
        n_value = row['n_value']
        equity = cash + position_shares * current_price

        if position_shares > 0 and (current_price <= stop_price or current_price < row['exit_low']):
            shares_to_sell = position_shares
            fill_price, trade_value, fee, cash = execute_sell(cash, shares_to_sell, current_price)
            position_shares = 0
            unit_count = 0
            next_add_price = None
            stop_price = None
            trade_count += 1
            trade_details.append(
                {
                    'Date': trade_date,
                    'Action': 'SELL',
                    'Shares': shares_to_sell,
                    'SignalPrice': round(current_price, 4),
                    'FillPrice': round(fill_price, 4),
                    'TradeValue': round(trade_value, 2),
                    'Fee': round(fee, 2),
                    'CashAfter': round(cash, 2),
                    'PositionAfter': position_shares,
                    'EquityAfter': round(cash, 2),
                }
            )
            equity_curve.append(
                {
                    'Date': trade_date,
                    'Close': round(current_price, 4),
                    'Cash': round(cash, 2),
                    'PositionShares': position_shares,
                    'MarketValue': 0.0,
                    'Equity': round(cash, 2),
                }
            )
            continue

        if position_shares == 0 and current_price > row['entry_high']:
            shares = calculate_unit_shares(equity, cash, current_price, n_value)
            if shares <= 0:
                equity_curve.append(
                    {
                        'Date': trade_date,
                        'Close': round(current_price, 4),
                        'Cash': round(cash, 2),
                        'PositionShares': position_shares,
                        'MarketValue': round(position_shares * current_price, 2),
                        'Equity': round(cash + position_shares * current_price, 2),
                    }
                )
                continue

            fill_price, trade_value, fee, cash = execute_buy(cash, shares, current_price)
            position_shares += shares
            unit_count = 1
            breakout_count += 1
            next_add_price = current_price + ADD_UNIT_STEP * n_value
            stop_price = current_price - STOP_LOSS_N * n_value
            trade_details.append(
                {
                    'Date': trade_date,
                    'Action': 'BUY',
                    'Shares': shares,
                    'SignalPrice': round(current_price, 4),
                    'FillPrice': round(fill_price, 4),
                    'TradeValue': round(trade_value, 2),
                    'Fee': round(fee, 2),
                    'CashAfter': round(cash, 2),
                    'PositionAfter': position_shares,
                    'EquityAfter': round(cash + position_shares * current_price, 2),
                }
            )
            equity_curve.append(
                {
                    'Date': trade_date,
                    'Close': round(current_price, 4),
                    'Cash': round(cash, 2),
                    'PositionShares': position_shares,
                    'MarketValue': round(position_shares * current_price, 2),
                    'Equity': round(cash + position_shares * current_price, 2),
                }
            )
            continue

        while position_shares > 0 and unit_count < MAX_UNITS and current_price >= next_add_price:
            equity = cash + position_shares * current_price
            shares = calculate_unit_shares(equity, cash, current_price, n_value)
            if shares <= 0:
                break

            fill_price, trade_value, fee, cash = execute_buy(cash, shares, current_price)
            position_shares += shares
            unit_count += 1
            add_count += 1
            next_add_price += ADD_UNIT_STEP * n_value
            stop_price = current_price - STOP_LOSS_N * n_value
            trade_details.append(
                {
                    'Date': trade_date,
                    'Action': 'ADD',
                    'Shares': shares,
                    'SignalPrice': round(current_price, 4),
                    'FillPrice': round(fill_price, 4),
                    'TradeValue': round(trade_value, 2),
                    'Fee': round(fee, 2),
                    'CashAfter': round(cash, 2),
                    'PositionAfter': position_shares,
                    'EquityAfter': round(cash + position_shares * current_price, 2),
                }
            )

        equity_curve.append(
            {
                'Date': trade_date,
                'Close': round(current_price, 4),
                'Cash': round(cash, 2),
                'PositionShares': position_shares,
                'MarketValue': round(position_shares * current_price, 2),
                'Equity': round(cash + position_shares * current_price, 2),
            }
        )

    if position_shares > 0:
        final_price = dataframe.iloc[-1]['close']
        final_date = dataframe.iloc[-1]['time_key'][:10]
        shares_to_sell = position_shares
        fill_price, trade_value, fee, cash = execute_sell(cash, shares_to_sell, final_price)
        position_shares = 0
        trade_count += 1
        trade_details.append(
            {
                'Date': final_date,
                'Action': 'FORCE_SELL',
                'Shares': shares_to_sell,
                'SignalPrice': round(final_price, 4),
                'FillPrice': round(fill_price, 4),
                'TradeValue': round(trade_value, 2),
                'Fee': round(fee, 2),
                'CashAfter': round(cash, 2),
                'PositionAfter': position_shares,
                'EquityAfter': round(cash, 2),
            }
        )

        if equity_curve:
            equity_curve[-1]['Cash'] = round(cash, 2)
            equity_curve[-1]['PositionShares'] = position_shares
            equity_curve[-1]['MarketValue'] = 0.0
            equity_curve[-1]['Equity'] = round(cash, 2)

    profit_pct = (cash - initial_capital) / initial_capital * 100
    return {
        'breakouts': breakout_count,
        'adds': add_count,
        'trades': trade_count,
        'return_pct': profit_pct,
        'final_equity': cash,
        'trade_details': trade_details,
        'equity_curve': equity_curve,
    }


quote_ctx = OpenQuoteContext(host='127.0.0.1', port=11111)
results = []
all_trade_details = []
all_equity_curves = []

try:
    tech_stocks = load_hstech_constituents(quote_ctx)
    print(f"\n已自動獲取 {len(tech_stocks)} 隻恆生科技指數成分股，開始進行海龜策略回測...\n")

    for stock_code, stock_name in tech_stocks:
        ret, data = fetch_history_kline(quote_ctx, stock_code, START_DATE, END_DATE)

        if ret != RET_OK or data.empty:
            print(f"[{stock_code} {stock_name}] 獲取數據失敗，跳過...")
            time.sleep(0.2)
            continue

        df = prepare_turtle_indicators(data)
        result = backtest_turtle_strategy(df, INITIAL_CAPITAL)
        equity_curve_df = pd.DataFrame(result['equity_curve'])
        monthly_equity_df, overall_monthly_return, stock_monthly_return = compute_monthly_return_stats(
            equity_curve_df.assign(Code=stock_code, Name=stock_name)
        )
        print(
            f"{stock_code:>9} {stock_name:<10} | 突破: {result['breakouts']:>2} 次 | "
            f"加碼: {result['adds']:>2} 次 | 交易: {result['trades']:>2} 趟 | "
            f"報酬率: {result['return_pct']:>8.2f}% | 月均: {stock_monthly_return:>7.2f}%"
        )

        for trade in result['trade_details']:
            trade['Code'] = stock_code
            trade['Name'] = stock_name
            all_trade_details.append(trade)

        for point in result['equity_curve']:
            point['Code'] = stock_code
            point['Name'] = stock_name
            all_equity_curves.append(point)

        # 計算各項風險指標
        stock_max_dd = calculate_max_drawdown(equity_curve_df)
        stock_sharpe = calculate_sharpe_ratio(equity_curve_df)
        stock_ann_ret = calculate_annualized_return(equity_curve_df, INITIAL_CAPITAL)

        results.append(
            {
                'Code': stock_code,
                'Name': stock_name,
                'Breakouts': result['breakouts'],
                'Adds': result['adds'],
                'Trades': result['trades'],
                'Return(%)': round(result['return_pct'], 2),
                'FinalEquity': round(result['final_equity'], 2),
                'AvgMonthlyReturn(%)': round(stock_monthly_return, 2),
                'MaxDrawdown(%)': round(stock_max_dd, 2),
                'SharpeRatio': round(stock_sharpe, 2),
                'AnnualizedReturn(%)': round(stock_ann_ret, 2),
            }
        )
        time.sleep(0.2)

finally:
    quote_ctx.close()


if results:
    result_df = pd.DataFrame(results)
    equity_curve_df = pd.DataFrame(all_equity_curves)
    trade_details_df = pd.DataFrame(all_trade_details)
    monthly_equity_df, portfolio_avg_monthly_return, stock_avg_monthly_return = compute_monthly_return_stats(
        equity_curve_df
    )

    # 計算投資組合計略的風險指標
    portfolio_max_dd = calculate_max_drawdown(equity_curve_df)
    portfolio_sharpe = calculate_sharpe_ratio(equity_curve_df)
    portfolio_ann_ret = calculate_annualized_return(equity_curve_df, INITIAL_CAPITAL)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    result_df.to_csv(OUTPUT_DIR / 'turtle_backtest_summary.csv', index=False, encoding='utf-8-sig')
    trade_details_df.to_csv(OUTPUT_DIR / 'turtle_trade_details.csv', index=False, encoding='utf-8-sig')
    equity_curve_df.to_csv(OUTPUT_DIR / 'turtle_equity_curve.csv', index=False, encoding='utf-8-sig')
    monthly_equity_df.to_csv(OUTPUT_DIR / 'turtle_monthly_returns.csv', index=False, encoding='utf-8-sig')

    print("\n" + "=" * 80)
    print("                    恆生科技指數成分股海龜策略回測總結                      ")
    print("=" * 80)

    for _, row in result_df.iterrows():
        print(
            f"{row['Code']:>9}  {row['Name']:<10} | 突破: {row['Breakouts']:>2} | "
            f"加碼: {row['Adds']:>2} | 交易: {row['Trades']:>2} | 報酬率: {row['Return(%)']:>8.2f}% | "
            f"月均: {row['AvgMonthlyReturn(%)']:>6.2f}% | 最大回撤: {row['MaxDrawdown(%)']:>7.2f}% | "
            f"夏普: {row['SharpeRatio']:>5.2f} | 年化: {row['AnnualizedReturn(%)']:>7.2f}%"
        )

    print("-" * 80)
    print(f">> 所有股票平均報酬率:   {result_df['Return(%)'].mean():.2f}%")
    print(f">> 每檔股票平均月回報:   {stock_avg_monthly_return:.2f}%")
    print(f">> 策略整體平均月回報: {portfolio_avg_monthly_return:.2f}%")
    print(f">> 策略勝率 (正報酬比例): {(result_df['Return(%)'] > 0).mean() * 100:.0f}%")
    print("-" * 80)
    print(f">> 策略組合最大回撤:     {portfolio_max_dd:.2f}%")
    print(f">> 策略組合計普比率:     {portfolio_sharpe:.2f}")
    print(f">> 策略組合年化報酬率:   {portfolio_ann_ret:.2f}%")
    print("-" * 80)
    print(f">> 交易明細 CSV: {OUTPUT_DIR / 'turtle_trade_details.csv'}")
    print(f">> 資金曲線 CSV: {OUTPUT_DIR / 'turtle_equity_curve.csv'}")
    print(f">> 月回報 CSV:   {OUTPUT_DIR / 'turtle_monthly_returns.csv'}")
    
    # 生成 Excel 總報表
    excel_path = OUTPUT_DIR / 'turtle_backtest_report.xlsx'
    excel_file = generate_excel_report(
        result_df, equity_curve_df, trade_details_df, monthly_equity_df,
        portfolio_max_dd, portfolio_sharpe, portfolio_ann_ret,
        portfolio_avg_monthly_return, stock_avg_monthly_return,
        excel_path
    )
    if excel_file:
        print(f">> Excel 總報表: {excel_file}")
else:
    print('沒有任何成功回測的資料。')
