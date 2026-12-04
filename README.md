# 三原・尾道・福山 営業ターゲット調査

鉄道広告の新規開拓に向けて、建設・造船・不動産の会社と業界を調べた資料です。

## ファイル
- `三原尾道福山_ターゲット一覧.xlsx` … 営業ターゲット、PEST、Meta広告事例、ペルソナ、ジャーニー、情報源、自動収集したニュース
- `data/news.csv` … 自動で集めたニュース（見出しとリンクだけ）
- `data/updates.csv` … 日銀・財務局・労働局・国交省のページの新着リンク
- `tools/scrape_config.json` … 検索キーワードと見に行くページの設定（ここを書き換えれば対象を増減できる）
- `tools/scraper.py` … 収集スクリプト
- `tools/build_workbook.py` … Excel を作るスクリプト

## 自動収集
GitHub Actions（`.github/workflows/weekly-scrape.yml`）が毎週月曜 7:13（日本時間）に
収集 → Excel 作り直し → コミットを行う。Actions の画面から手動で実行することもできる。

手元で動かす場合:

```
pip install openpyxl
python3 tools/scraper.py
python3 tools/build_workbook.py
```

## 注意
- ニュースは Google ニュースの RSS を使う。利用条件は「個人のフィードリーダーでの閲覧用」なので、本文は保存せず、社外にも配布しない。
- Excel は毎回作り直すため、Excel に直接書き込んだメモ（ステータス・担当など）は上書きされる。
