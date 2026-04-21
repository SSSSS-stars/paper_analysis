# paper_analysis
論文からmediumやfeederやらなんやらがどのくらい使われているかを抽出してexcel表として出力する

## 使い方

```bash
python /home/runner/work/paper_analysis/paper_analysis/paper_analysis.py \
  --accessions PRJNA123456 GSE123456 \
  --output-dir /home/runner/work/paper_analysis/paper_analysis/output
```

- 入力: PRJNA / GSE などのアクセッション番号
- 処理:
  - Europe PMC から該当論文を検索
  - 抄録と取得できる場合は全文テキストを保存
  - day情報、および feeder/matrix/media 変更に関する文を抽出
- 出力:
  - `output/papers/*.txt`（論文テキスト）
  - `output/paper_protocol_analysis_YYYYMMDD_HHMMSS.xlsx`
    - `Summary` シート: 論文の要約とメタデータ
    - `Timeline` シート: day と培養条件変更イベント
