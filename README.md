# バリアント病原性分類 更新調査ツール

バリアント一覧のエクセルから、次の3つを自動で行い、結果をエクセルで出力します。

1. **ClinVar** の最新判定（集約判定・レビュー状況・最終評価日）を取得
2. **LitVar2** と **PubMed** で、そのバリアントを扱った症例報告・機能解析の論文を収集
3. 表の判定との違い、表記の不一致、最近の機能解析論文などを**メモ**として整理

使い方は3通りあります。

| 版 | 必要なもの | 論文の検索先 |
|---|---|---|
| **HTML版**（`index.html`） | ブラウザだけ | Europe PMC（PubMed 収載論文の抄録＋オープンアクセス論文の全文） |
| Web アプリ（Streamlit, `app.py`） | Python | LitVar2 ＋ PubMed 抄録 |
| コマンドライン（`variant_update.py`） | Python | LitVar2 ＋ PubMed 抄録 |

## HTML版（いちばん手軽）
- `index.html` をダウンロードしてダブルクリックで開くか、GitHub Pages の URL を開きます。
- エクセルを選んで「調査を開始」を押すと、終わったところで結果のエクセルをダウンロードできます。
- 処理はすべてブラウザの中で行います。ファイルそのものはどこにも送信されません。
- GitHub Pages で公開するには、リポジトリの Settings → Pages で Branch を `main` / `/ (root)` にして Save します。
- LitVar2 はブラウザから直接呼び出せないため、HTML版では Europe PMC を使います。集まる論文は Python 版と完全には一致しません。

## Web アプリとして使う

### ローカルで起動
```bash
pip install -r requirements.txt
streamlit run app.py
```
ブラウザで http://localhost:8501 が開きます。エクセルをアップロードして「調査を開始」を押してください。

### Streamlit Community Cloud で公開
1. このリポジトリを public にする
2. https://share.streamlit.io/ に GitHub でサインインし、「Create app」→ このリポジトリ・ブランチ `main`・ファイル `app.py` を選んで Deploy

## コマンドラインで使う
```bash
pip install openpyxl
python variant_update.py variant.xlsx                     # → variant_update_YYYY-MM-DD.xlsx
python variant_update.py variant.xlsx --since 2025 --api-key XXXX -o result.xlsx
```

| オプション | 内容 |
|---|---|
| `--since` | 何年以降の論文を「最近」とみなすか（既定: 昨年） |
| `--api-key` | NCBI API キー（任意）。付けると約3倍速くなります |
| `--email` | NCBI に伝える連絡先（任意） |
| `-o` | 出力ファイル名 |

## 入力エクセルの形式
1行目が見出しで、`遺伝子` `転写産物` `HGVS_c` `HGVS_p` `ACMG` `ClinVar判定` の列を読み取ります（列の順番は自由）。
例は [`sample_variants.xlsx`](sample_variants.xlsx) を見てください。

- 同じ遺伝子・同じ HGVS_c の行は、1つのバリアントとしてまとめて調べます。
- HGVS_c が `c.` で始まらない行（CNV など）は、自動検索の対象外です。

## 出力エクセルのシート
| シート | 内容 |
|---|---|
| バリアント別まとめ | ClinVar の現在の判定、表との違い、論文数、メモ（要確認は黄色） |
| 論文リスト | PMID・年・筆頭著者・タイトル・DOI・種類（タイトルからの推定） |
| 元の表＋更新 | 元の表の各行の右側に、ClinVar の現在の判定・変化・論文数・メモを追加 |
| 調査方法 | 検索の手順と注意点 |

## 検索の仕組み
- **ClinVar**: E-utilities で `遺伝子[gene] AND "c.表記"` を検索します。見つからなければ、表記ゆれ（`dupA`→`dup`）、p.表記、転写産物番号の順に検索します。別の転写産物で登録されているもの（例: MECP2 NM_004992 c.473C>T = NM_001110792 c.509C>T）は、アミノ酸変化で照合します。
- **論文**: LitVar2 で、遺伝子名とバリアント名が完全に一致するものを集めます。ミスセンスでは、PubMed の抄録検索も併用します。ClinVar の rsID で集めた論文は、同じ位置の別の置換を含みうるため「参考」として分けます。

## 注意
- 研究・業務補助用のツールです。分類の変更は、必ず原典を確認したうえで判断してください。
- 論文の「種類」はタイトルの語句からの自動推定です。
- 遺伝子名と HGVS 表記は NCBI に送信されます。患者 ID など個人を特定できる情報は入力しないでください。Web アプリは、アップロードされたファイルを保存しません。
- 71バリアントの処理に、API キーなしで約10分かかります。

## データソース
- [ClinVar](https://www.ncbi.nlm.nih.gov/clinvar/) / [PubMed](https://pubmed.ncbi.nlm.nih.gov/)（NCBI E-utilities）
- [LitVar2](https://www.ncbi.nlm.nih.gov/research/litvar2/)

## ライセンス
MIT
