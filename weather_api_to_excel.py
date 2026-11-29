"""
Pythonサンプル2本目: API連携ツール — 天気予報API → Excel
題材: Open-Meteo (https://open-meteo.com) の無料・登録不要API
  - 東京の7日間の天気予報(最高/最低気温・降水確率)を取得する
  - Excel (weather_YYYY-MM-DD.xlsx) に出力する
使い方:
  pip install requests openpyxl
  python weather_api_to_excel.py
注意:
  - APIキー不要。登録も不要なので、初心者の2本目に最適
  - 都市を変えたい時は下の CITIES の中から選ぶか、緯度・経度を追加する
  - API連携では「JSONを辞書として読む」のが基本。HTMLの解析は不要
  - このスクリプトは requests のタイムアウトと例外処理つき
"""

import requests
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

# 都市名: (緯度, 経度) — 東京が既定。名古屋・大阪もすぐ試せる
CITIES = {
    "東京": (35.68, 139.69),
    "名古屋": (35.18, 136.90),
    "大阪": (34.69, 135.50),
}
CITY = "大阪"

API_URL = "https://api.open-meteo.com/v1/forecast"


def fetch_forecast(city: str) -> list[dict]:
    """指定した都市の7日間の天気予報を dict のリストで返す。失敗時は空リスト。"""
    lat, lon = CITIES[city]
    params = {
        "latitude": lat,
        "longitude": lon,
        "daily": "temperature_2m_max,temperature_2m_min,precipitation_probability_max",
        "timezone": "Asia/Tokyo",
        "forecast_days": 14,
    }
    try:
        response = requests.get(API_URL, params=params, timeout=10)
        response.raise_for_status()
    except requests.RequestException as exc:
        print(f"APIの取得に失敗: {exc}")
        return []

    data = response.json()  # JSON → Pythonの辞書に変換される
    daily = data.get("daily", {})
    dates = daily.get("time", [])
    max_temps = daily.get("temperature_2m_max", [])
    min_temps = daily.get("temperature_2m_min", [])
    rain_probs = daily.get("precipitation_probability_max", [])

    forecast = []
    for day, hi, lo, rain in zip(dates, max_temps, min_temps, rain_probs):
        forecast.append(
            {
                "date": day,
                "max_temp": hi,
                "min_temp": lo,
                "rain_prob": rain if rain is not None else 0,
            }
        )
    return forecast


def main() -> None:
    forecast = fetch_forecast(CITY)
    if not forecast:
        print("予報が取得できませんでした。ネット接続を確認してください。")
        return

    for row in forecast:
        print(
            f"{row['date']}: 最高{row['max_temp']}℃ / "
            f"最低{row['min_temp']}℃ / 降水確率{row['rain_prob']}%"
        )
    print(f"合計 {len(forecast)}日分")

    wb = Workbook()
    ws = wb.active
    ws.title = "weather"
    headers = ["日付", "最高気温(℃)", "最低気温(℃)", "降水確率(%)"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for row in forecast:
        ws.append([row["date"], row["max_temp"], row["min_temp"], row["rain_prob"]])
    for col, width in zip("ABCD", [14, 14, 14, 14]):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(forecast) + 1}"

    filename = f"weather_{date.today().isoformat()}.xlsx"
    wb.save(filename)
    print(f"保存しました: {filename}")

    # 簡単な集計も表示する (ポートフォリオで見せられるポイント)
    hottest = max(forecast, key=lambda r: r["max_temp"])
    coldest = min(forecast, key=lambda r: r["min_temp"])
    rainiest = max(forecast, key=lambda r: r["rain_prob"])
    avg_max = sum(r["max_temp"] for r in forecast) / len(forecast)
    print(f"{len(forecast)}日間の最高気温の平均: {avg_max:.1f}℃")
    print(f"いちばん暑い日: {hottest['date']} ({hottest['max_temp']}℃)")
    print(f"いちばん寒い日: {coldest['date']} (最低{coldest['min_temp']}℃)")
    print(f"雨の確率が最も高い日: {rainiest['date']} ({rainiest['rain_prob']}%)")


if __name__ == "__main__":
    main()
