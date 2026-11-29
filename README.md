# python-sample-2

Open-Meteoの無料天気予報APIから天気予報を取得し、Excelに出力するツールです。
APIのJSONレスポンスをPythonの辞書として読み、最高・最低気温と降水確率を日ごとに整理してExcelに書き出します。
都市と予報日数はコード内の設定で変更できます（大阪・14日間でも実行済み）。

## 使い方

pip install requests openpyxl
python weather_api_to_excel.py
