# TDNet 決算短信 経営成績概況スクレイパー

TDNet（東証適時開示）の**決算短信 XBRL ZIP** から「**経営成績等の概況**」テキストを自動抽出し、CSV に蓄積するスクレイパー。
実行するたびに GitHub 上の CSV に新データが追記され、定性情報のデータベースが育ちます。

---

## 特徴

| 機能 | 内容 |
|------|------|
| **定性情報の自動抽出** | TDNet 公開ページから決算短信 ZIP を取得し、HTML 内の「経営成績等の概況」セクションを抽出 |
| **累積 CSV** | 実行ごとに `zip_url` で重複排除しながら既存 CSV に追記。データが蓄積し続ける |
| **GitHub 自動 push** | 抽出後に GitHub Contents API で CSV を自動コミット。複数端末からでも重複しない |
| **`--since-last`** | 既存 CSV の最新日翌日から今日まで自動的に期間を決定。定期実行に最適 |
| **JPX ticker フィルター** | JPX 上場銘柄リスト（`data_j.xls`）を参照し、ETF・REIT・外国株等（約664銘柄）を自動除外。デフォルト ON |
| **HTTP 429 対応** | `Retry-After` ヘッダを尊重した待機でレート制限を安全に回避 |
| **多様な見出しパターン** | 「経営成績等の概況」「業績の概況」「当期の概況」「Results of operations」など 20+ パターンに対応 |
| **2 段階抽出** | DOM 解析（主）→ 行ベース解析（フォールバック）の 2 段階で取りこぼしを最小化 |
| **ローカル ZIP 検証** | `--local-zip-glob` でダウンロード済み ZIP を一括検証（ネットワーク不要） |

---

## インストール

```bash
pip install requests beautifulsoup4 lxml pandas xlrd
```

- `xlrd` は JPX ticker フィルター（`--jpx-filter`）に必要。未インストールでも動作するが、フィルターが無効になり警告が出ます。

Python 3.10 以上を推奨。

---

## クイックスタート

### 直近 7 日分を取得して GitHub に蓄積

```bash
python tdnet_mgmt_overview_scrape.py \
  --days 7 \
  --gh-push \
  --gh-token $GH_TOKEN \
  --gh-owner yukizi1113 \
  --gh-repo TDNet_mgmt_overview
```

### 前回以降を自動判定して追記（定期実行向け）

```bash
python tdnet_mgmt_overview_scrape.py \
  --since-last \
  --gh-push \
  --gh-token $GH_TOKEN \
  --gh-owner yukizi1113 \
  --gh-repo TDNet_mgmt_overview
```

- 既存 CSV の最新日翌日〜今日を自動計算。
- GitHub 上の最新 CSV を先に pull してからマージするため、複数端末から実行しても重複しない。

### 特定期間を指定（累積なし・ローカル保存のみ）

```bash
python tdnet_mgmt_overview_scrape.py \
  --start-date 2026-01-19 \
  --end-date 2026-02-17 \
  --no-accumulate \
  --out tdnet_20260119_20260217.csv
```

### ローカル ZIP を一括検証

```bash
python tdnet_mgmt_overview_scrape.py \
  --local-zip-glob "/data/tdnet_zips/*.zip" \
  --out local_extract.csv
```

---

## 全 CLI オプション

### 日付範囲

| オプション | デフォルト | 説明 |
|-----------|-----------|------|
| `--date` | `` | 単日指定 `YYYY-MM-DD` |
| `--start-date` | `` | 期間開始 `YYYY-MM-DD` |
| `--end-date` | `` | 期間終了 `YYYY-MM-DD` |
| `--days` | `31` | `date`/`start`/`end` 未指定時の遡及日数 |
| `--since-last` | off | 既存 CSV の最新日翌日〜今日を自動設定 |

### 出力・累積

| オプション | デフォルト | 説明 |
|-----------|-----------|------|
| `--out` | 自動命名 | ローカル出力 CSV パス |
| `--accumulate` | **ON** | 既存 CSV に `zip_url` で重複排除しながら追記 |
| `--no-accumulate` | — | 追記せず新規 CSV として保存 |

### GitHub 自動 push

| オプション | デフォルト | 説明 |
|-----------|-----------|------|
| `--gh-push` | off | 実行後に GitHub へ自動 push |
| `--gh-token` | 環境変数 `GH_TOKEN` | GitHub Personal Access Token |
| `--gh-owner` | `` | GitHub オーナー名（例: `yukizi1113`） |
| `--gh-repo` | `` | GitHub リポジトリ名（例: `TDNet_mgmt_overview`） |
| `--gh-branch` | `main` | ブランチ名 |
| `--gh-csv-path` | `tdnet_mgmt_overview.csv` | GitHub 上の CSV ファイルパス |

### スクレイピング挙動

| オプション | デフォルト | 説明 |
|-----------|-----------|------|
| `--sleep` | `0.8` | リクエスト間隔（秒） |
| `--max-pages` | `120` | 1 日あたりの最大ページ数 |
| `--desc` | off | 新しい日 → 古い日の順で取得 |
| `--allow-summary-fallback` | off | `qualitative.htm` 不在時に `summary` 系 HTML も候補化 |
| `--quiet` | off | 進捗メッセージを抑制 |
| `--local-zip-glob` | `` | ローカル ZIP の glob パターン（TDNet アクセス不要） |

### JPX ticker フィルター

| オプション | デフォルト | 説明 |
|-----------|-----------|------|
| `--jpx-filter` | **ON** | JPX 上場銘柄リストを参照してノイズ銘柄を除外 |
| `--no-jpx-filter` | — | フィルターを無効化（全銘柄を対象にする） |
| `--jpx-url` | JPX 公式 URL | 上場銘柄リスト XLS の URL（通常変更不要） |

**除外される市場・商品区分**（`data_j.xls` の D 列）:

| 区分 | 除外理由 |
|------|---------|
| ETF・ETN | 投資信託・指数連動商品（事業会社の業績情報なし） |
| PRO Market | プロ投資家向け市場（決算短信に定性情報が少ない） |
| プライム（外国株式） | 外国企業（日本語の経営成績概況なし） |
| スタンダード（外国株式） | 同上 |
| グロース（外国株式） | 同上 |
| REIT・ベンチャーファンド・カントリーファンド・インフラファンド | 不動産投資信託等（事業会社とは異なる開示形式） |
| 出資証券 | 協同組合等の出資証券 |

フィルターは実行時に JPX から `data_j.xls` をダウンロードして適用します（約 4,400 銘柄中 664 銘柄程度が除外対象）。

---

## 出力 CSV のカラム

| カラム | 内容 |
|--------|------|
| `date` | 開示日（`YYYY-MM-DD`） |
| `time` | 開示時刻（`HH:MM`） |
| `code` | 証券コード（4 桁 or 英数混合 3+1） |
| `company` | 会社名 |
| `title` | 開示タイトル（例: `2025年9月期 決算短信〔日本基準〕（連結）`） |
| `zip_url` | XBRL ZIP の URL（重複排除キー） |
| `mgmt_overview_found` | 抽出成功: `1`、失敗: 空欄 |
| `mgmt_overview_heading` | 抽出した見出しテキスト |
| `mgmt_overview_text` | 抽出した本文テキスト |
| `source_html` | ZIP 内で使用した HTML ファイル名 |
| `extract_method` | 抽出方法（詳細は後述） |
| `note` | 失敗理由（`no_html_in_zip` / `section_not_found_in_candidate_html` 等） |
| `error` | 例外メッセージ（ZIP 取得失敗時） |

---

## 抽出ロジックの詳細

### ファイル優先順位（ZIP 内 HTML の選択）

ZIP 内の HTML ファイルをスコアリングして最優先候補を選択します。

```
qualitative.htm (完全一致)  +1000
qualitative を含む名前     +400
xbrldata/attachment/ 配下  +120
teisei/management/result 等 +60
ファイルサイズ（大きいほど本文が多い可能性）
```

`allow_summary_fallback` 未指定時は `summary` 系ファイルは候補から除外。

### 2 段階テキスト抽出

#### Stage 1: DOM 解析（`_extract_by_dom`）

```
1. PERF_SECTION_PATTERNS（経営成績系見出し）で開始タグを検索
   → 見つかれば配下テキストを収集（STOP_PATTERNSで停止）
   → 複合見出し（経営成績・財政状態）で空の場合は配下を再探索

2. QUAL_TOP_PATTERNS（定性的情報トップ見出し）で再探索
   → 配下に経営成績見出しがあればそこから収集
   → なければトップ配下をSTOP_PATTERNSまで収集
```

#### Stage 2: 行ベース解析（`_extract_by_lines`）

DOM 解析で取れなかった場合のフォールバック。HTML タグを除去した行単位で見出しを探し、STOP パターンまでを収集。

### 見出しスコアリング

同一パターンに複数候補がある場合、以下でスコアリングして最優先を選択：

```
h1-h6 タグ                  +120〜96（レベルが低いほど高スコア）
CSS クラスに head/title 等  +35
strong/b タグ               +10
目次（点線リーダ）          -220
テキスト 120 文字超         -20
経営成績/業績系キーワード   +18
見通し/予想/次期系          -60
```

### STOP パターン（収集停止条件）

以下の見出しが現れると収集を停止：

- 財政状態 / 連結財政状態
- キャッシュ・フロー
- セグメント
- 業績予想
- 配当
- 重要事象 / 継続企業

ただし「経営成績・財政状態」のような複合見出しでは即停止しません。

### `extract_method` の値

| 値 | 内容 |
|----|------|
| `dom_perf_direct` | PERF パターンの直接ヒットから DOM 収集 |
| `dom_perf_sub_within_perf` | 複合見出し配下の経営成績サブ見出しから収集 |
| `dom_qual_sub` | QUAL トップ配下の経営成績サブ見出しから収集 |
| `dom_qual_top` | QUAL トップからの STOP までの収集 |
| `line_fallback` | DOM 失敗後の行ベースフォールバック |
| `line_fallback_last` | 四半期累計期間行のみ検出 |

---

## CSV 蓄積の仕組み

```
実行
 │
 ├─ [--accumulate ON] GitHub から最新 CSV を pull
 │                    ↓ なければローカルファイルを読み込み
 │
 ├─ 指定期間の TDNet を新規スクレイピング
 │
 ├─ zip_url で重複排除しながら既存データに追記
 │   （既存データは変更しない）
 │
 ├─ ローカルに保存
 │
 └─ [--gh-push] GitHub Contents API でコミット
                commit message に追加行数・合計行数を記録
```

複数端末や cron から実行しても、GitHub を source of truth として先に pull するため重複は発生しません。

---

## 定期実行の設定例（Windows タスクスケジューラ）

毎営業日 17:00 に直近 2 日分を取得して自動蓄積する場合：

```bat
python "C:\path\to\tdnet_mgmt_overview_scrape.py" ^
  --since-last ^
  --gh-push ^
  --gh-token %GH_TOKEN% ^
  --gh-owner yukizi1113 ^
  --gh-repo TDNet_mgmt_overview
```

---

## 環境変数

```dotenv
GH_TOKEN=your_github_token_here
```

`--gh-token` の代わりに環境変数 `GH_TOKEN` を使用できます。

---

## バージョン履歴

| バージョン | 主な変更 |
|-----------|---------|
| v7 | CSV 蓄積機能（`--accumulate`）、`--since-last`、GitHub 自動 push（`--gh-push`）、HTTP 429 対応、JPX ticker フィルター（`--jpx-filter`）を追加 |
| v6 | 期間指定（`--days`/`--start-date`/`--end-date`）、複合見出し修正、`extract_method`/`source_html`/`note` 列追加 |
