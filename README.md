# CSV Sales Report

売上データのCSVを月別・店舗別・カテゴリ別に集計し、グラフ付きのExcelレポートを作成するサンプルプロジェクトです。

## 必要な環境

- Python 3
- `pandas`
- `openpyxl`

## セットアップ

プロジェクトのフォルダで、依存ライブラリをインストールします。

```bash
python3 -m pip install -r requirements.txt
```

## 使い方

### GUIで作成する

```bash
python3 report_gui.py
```

「参照…」からCSVファイルを選ぶか、ファイル名やパスを入力します。
「＋ CSVを追加」で複数ファイルを指定できます。「保存先を選択…」でExcelの保存場所を選び、「Excelレポートを作成」を押します。
相対パスはアプリと同じフォルダを基準にします。ドラッグ＆ドロップには対応していません。

GUIにはPythonの `tkinter` が必要です。`No module named '_tkinter'` などが表示された場合は、利用中のPythonに対応するTkサポートを用意してください。

### コマンドラインで作成する

サンプル売上データを生成する場合:

```bash
python3 make_dummy_data.py
```

`sales.csv` を読み込み、`monthly_report.xlsx` を作成する場合:

```bash
python3 aggregate.py
```

別のCSVを入力する場合は、ファイルパスを指定できます。

```bash
python3 aggregate.py path/to/sales.csv
```

複数のCSVと保存先も指定できます。

```bash
python3 aggregate.py sales.csv other.csv -o report.xlsx
```

## 入力データ

`sales.csv` はサンプルデータです。`make_dummy_data.py` を実行すると、同じファイルが再生成されます。

## 出力

レポートには月次サマリー、店舗別、カテゴリ別、商品別ランキングのほか、「取込結果」「要確認」シートが含まれます。不正な明細は除外され、重複候補は集計に含まれたまま「要確認」に記録されます。問題がある場合は暫定集計として確認してください。

集計できる明細がない場合は、指定したファイル名に `_import_errors` を付けた確認用Excelを作成します。コマンドラインでは異常終了を示す終了コードを返します。
