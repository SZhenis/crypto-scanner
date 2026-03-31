import os
import time
import requests
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots

# Конфигурация
API_KEY = os.getenv("COINGECKO_API_KEY", "YOUR_API_KEY_HERE")
BASE_URL = "https://api.coingecko.com/api/v3"

HEADERS = {
    "accept": "application/json",
    "x-cg-demo-api-key": API_KEY
}

def get_market_data(limit=250, page=1):
    """Получает список криптовалют, отсортированный по рыночной капитализации."""
    url = f"{BASE_URL}/coins/markets"
    params = {
        "vs_currency": "usd",
        "order": "market_cap_asc",
        "per_page": limit,
        "page": page,
        "sparkline": False
    }
    
    response = requests.get(url, headers=HEADERS, params=params)
    if response.status_code == 200:
        return response.json()
    return []

def main():
    print("Initiating market scan...")
    
    all_coins = []
    # Сбор данных с пагинацией (страницы 1-3)
    for p in range(1, 4):
        print(f"Fetching page {p}...")
        coins_batch = get_market_data(page=p)
        all_coins.extend(coins_batch)
        time.sleep(2) 

    # Фильтрация активов (цена < $0.1)
    cheap_coins = [c for c in all_coins if c.get('current_price') is not None and c['current_price'] < 0.1]
    print(f"Filtered {len(cheap_coins)} assets matching price criteria. Starting deep analysis...")

    test_limit = 50 
    summary_data = []
    historical_plots = {}

    # Сбор исторических данных по выбранным активам
    for coin in cheap_coins[:test_limit]:
        coin_id = coin['id']
        name = coin['symbol'].upper()
        
        hist_url = f"{BASE_URL}/coins/{coin_id}/market_chart"
        params = {"vs_currency": "usd", "days": 365}
        
        success = False
        max_retries = 3
        
        for attempt in range(max_retries):
            h_res = requests.get(hist_url, headers=HEADERS, params=params)
            
            if h_res.status_code == 200:
                data = h_res.json()
                prices = [p[1] for p in data['prices']]
                timestamps = [pd.to_datetime(p[0], unit='ms') for p in data['prices']]
                
                if prices: 
                    start_p = prices[0]
                    curr_p = prices[-1]
                    roi = ((curr_p - start_p) / start_p) * 100
                    
                    # Расчет 20-дневной скользящей средней (SMA-20)
                    sma_20 = sum(prices[-20:]) / 20 if len(prices) >= 20 else curr_p
                    trend = "Bullish" if curr_p > sma_20 else "Bearish"
                    
                    summary_data.append({
                        'Asset': name,
                        'Current Price (USD)': curr_p,
                        '1Y ROI (%)': roi,
                        'Trend (SMA-20)': trend
                    })
                    historical_plots[name] = (timestamps, prices)
                    
                    print(f"[{name}] Processed. ROI: {roi:.2f}%")
                success = True
                time.sleep(2.1) # Соблюдение Rate Limits (30 req/min)
                break 
                
            elif h_res.status_code == 429:
                print(f"Rate limit exceeded. Backing off for 10s... (Attempt {attempt+1}/{max_retries})")
                time.sleep(10)
            else:
                print(f"Error {h_res.status_code} processing {name}")
                break

        if not success:
            print(f"Skipped {name} due to fetch errors.")

    # Экспорт данных
    if not summary_data:
        print("No data collected. Exiting.")
        return

    print("Exporting data to Excel...")
    excel_file = "market_analysis_top50.xlsx"

    with pd.ExcelWriter(excel_file, engine='xlsxwriter') as writer:
        df_summary = pd.DataFrame(summary_data)
        df_summary.to_excel(writer, sheet_name='Summary', index=False)
        
        worksheet = writer.sheets['Summary']
        worksheet.set_column('A:A', 15)
        worksheet.set_column('B:C', 20)
        worksheet.set_column('D:D', 20)

    # Генерация визуализаций
    print("Generating HTML dashboard...")
    top_10_names = list(historical_plots.keys())[:10]

    fig = make_subplots(rows=len(top_10_names), cols=1, subplot_titles=top_10_names)

    for i, name in enumerate(top_10_names):
        data = historical_plots[name]
        fig.add_trace(go.Scatter(x=data[0], y=data[1], name=name, line=dict(color='#1f77b4')), row=i+1, col=1)

    fig.update_layout(
        height=300*len(top_10_names), 
        title_text="Top 10 Micro-Cap Assets Analysis", 
        showlegend=False,
        plot_bgcolor='white'
    )
    
    # Сетка для графиков
    fig.update_xaxes(showgrid=True, gridcolor='lightgrey')
    fig.update_yaxes(showgrid=True, gridcolor='lightgrey')

    html_file = "market_dashboard.html"
    fig.write_html(html_file)

    print("Pipeline execution completed successfully.")
    print(f"Outputs: {excel_file}, {html_file}")

if __name__ == "__main__":
    main()