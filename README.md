# Instagram運用代行 効率化ツール

SNS運用代行業務を **Claude（このClaude Code環境）＋ Slack連携** で効率化するためのツール一式です。
**人間がやるべき領域は人間に残し、定型・反復・生成・集計をAIに寄せる** 設計になっています。

> AIエンジンは Claude 本体を使用します（DeepSeekは不要）。Instagram API連携も不要 — レポートは
> **スクショを渡すとAIが数値を読み取り、Excelを自動生成** します。

---

## 何ができるか

| やりたいこと | 使うもの | 概要 |
|---|---|---|
| 月次レポート作成 | スキル `insta-report` ＋ `scripts/generate_report.py` | インサイトのスクショ→数値抽出→Excelレポート自動生成→Slack投稿 |
| 文章生成（キャプション/台本/企画/ハッシュタグ/プロフ文 等） | スキル `insta-content` | 叩き台を複数案で量産 |
| 競合・人気投稿の分析 | スキル `insta-competitor` | スクショから数値化＋伸び要因の言語化 |
| 業務の人間/AI切り分け | `docs/01_作業切り分け_人間vsAI.md` | 全業務の区分表 |
| 初期ヒアリング | `docs/02_運用ヒアリングシート.md` | 戦略設計の土台シート |

---

## 使い方（基本：このClaudeに話しかけるだけ）

このリポジトリを開いたClaude Code（Web/アプリ）に、自然文で依頼します。

- **レポート**：インサイトのスクショを添付して「今月のレポート作って」
  → AIが数値を読み取り→確認用の表を提示→OKならExcel生成→（依頼があれば）Slack投稿
- **文章**：「このリールのキャプション3案」「カフェ向けリール台本」「保存狙いのハッシュタグ」
- **競合分析**：競合投稿のスクショを添付して「なんで伸びてるか分析して」

Slackに貼られた画像やメッセージも、Slack連携経由でAIが読み取って処理できます。

## レポート生成スクリプト（単体実行）

```bash
pip install -r scripts/requirements.txt
python3 scripts/generate_report.py templates/report_input.example.json -o report.xlsx
```

入力JSONの形式は `templates/report_input.example.json` を参照。
通常はスキル `insta-report` がスクショ読取り→JSON作成→スクリプト実行まで自動で行います。

---

## ディレクトリ構成

```
.
├── README.md
├── docs/
│   ├── 01_作業切り分け_人間vsAI.md   # 業務の区分表（人間/協働/AI）
│   └── 02_運用ヒアリングシート.md     # 初期設定の土台シート
├── scripts/
│   ├── generate_report.py            # スクショ由来の数値JSON → Excelレポート
│   └── requirements.txt
├── templates/
│   └── report_input.example.json     # レポート入力JSONのサンプル
└── .claude/skills/
    ├── insta-report/                 # スクショ→Excelレポート
    ├── insta-content/                # 文章コンテンツ叩き台生成
    └── insta-competitor/             # 競合/人気投稿分析
```

---

## 設計の原則

1. **判断・関係・現場・最終責任は人間**（ヒアリング/戦略/撮影/ミーティング/デザイン仕上げ）。
2. **生成・集計・整形・リサーチ一次処理はAI**（レポート/文章叩き台/数値抽出/競合整理）。
3. **数値は捏造しない**。スクショから読めない値は空欄。AIの読取りは必ず人間が確認。
4. AI生成物は“叩き台”。最終トーンと事業判断は人間が決める。
