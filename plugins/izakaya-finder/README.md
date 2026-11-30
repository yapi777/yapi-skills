# izakaya-finder

駅と条件から**飲み屋を探す**ための Claude Code プラグインです。スキルが1つ入っています。

| スキル | 何をするか | 頼み方の例 |
|---|---|---|
| `find-izakaya` | 人数・個室・喫煙・予算・ジャンル・雰囲気を選択肢で聞き、ホットペッパーグルメ API で候補を絞り込む。食べログ・Google マップなど複数サイトで口コミと条件を照合し、3〜5軒を根拠付きで提案する。各店に Google マップと駅からの徒歩ルートのリンクを付け、全候補を1枚で見られる Google マップのリンクも出す。Notion に書いて駅ごとに見たり、行った店の評価で候補を外したりもできる（任意） | 「〇〇駅で4人、個室のある店を探して」「金曜に飲みに行きたい。どこがいい？」 |

## 提案に入るもの

- 比較表（徒歩・価格帯・個室・喫煙・サイト別の評価）
- 各店の詳細: 条件の適合状況、サイトごとの点数と口コミ件数、口コミから見える良い点と注意点
- リンク: 予約ページ（ホットペッパーグルメ ＞ 食べログ ＞ その他の順）、Google マップ、駅からの徒歩ルート
- 全候補を1枚で見る Google マップのリンク: 保存が要らず、スマホでも開けて、そのまま人に送れます

確かめられなかった項目は推測で埋めず「未確認」と書きます。口コミが少なすぎる店（主要サイトの合計でおおむね30件未満）と、必須条件を満たさない店は出しません。

## インストール

Claude Code の中で:

```
/plugin marketplace add yapi777/yapi-skills
/plugin install izakaya-finder@yapi-skills
```

プラグインを使わずに入れる方法（`setup.sh` / `setup.ps1`）は、[リポジトリの README](../../README.md#インストール) を見てください。

## 必要なもの

| もの | 用途 | 必須？ |
|---|---|---|
| ホットペッパーグルメ Webサービスの API キー | 店の検索と絞り込み | 必須 |
| Python 3.10+ | 検索のスクリプト（追加のパッケージは不要） | 必須 |
| Web 検索のできる Claude Code | 複数サイトでの照合 | 必須 |
| Notion のコネクタ（MCP） | 提案を Notion に書く、行った店の評価で外す | 任意 |

### API キーの取り方

1. [リクルート Webサービスの登録ページ](https://webservice.recruit.co.jp/register/) にメールアドレスを登録します。キーがメールで届きます
2. 環境変数 `HOTPEPPER_API_KEY` に入れます

   ```powershell
   # Windows（PowerShell かコマンドプロンプト）
   setx HOTPEPPER_API_KEY "届いたキー"
   ```

   ```bash
   # macOS / Linux（~/.zshrc や ~/.bashrc に書く）
   export HOTPEPPER_API_KEY="届いたキー"
   ```

3. ターミナルと Claude Code（VS Code から使っているなら VS Code）を開き直します

キーはチャットに貼らず、リポジトリにも入れないでください。キーが無い状態でスキルを呼ぶと、この手順を案内して止まります。

## はじめて使うとき

1. 「〇〇駅で飲める店を探して」と頼みます（プラグインで入れた場合は `/izakaya-finder:find-izakaya` でも呼べます）。場所を言わなければ、エリアの候補から選べます
2. 人数・個室・喫煙・予算などを選択肢で聞かれます
3. 提案のあと、よく使う駅やいつもの条件を保存するか聞かれます。保存すると `~/.claude/yapi-skills/profile.md` に書かれ、次からは聞かれません
4. 「もっと安く」「もっと駅近」「別のジャンル」と続けて頼めば、条件を差し替えて探し直します

## Notion に書く（任意）

Notion のコネクタ（claude.ai の Notion 連携か、Notion の MCP サーバー）をつないでいると、次のことができます。

- **提案を Notion に書く**: 「飲み屋候補」データベースに1軒1行で書きます。「駅ごと」のビューで最寄り駅ごとにまとまるので、スマホの Notion アプリで見られます。各行を開くと、照合の要約とリンクがあります
- **行った店の評価で外す**: 自分の「行った店」データベース（店名・評価・予約ページの URL があるもの）を読み、評価が ★2 以下の店は候補から外します。★3 以上の店には「行ったことあり ★4」と印を付けます。基準はプロフィールで変えられます
- **評価を移す**: 飲み屋候補で評価と感想を入れておくと、次にスキルを呼んだとき（または「評価を反映して」と頼んだとき）に、行った店データベースへ移します。同じ店がもうあれば評価を更新し、感想は日付付きで足します

### Notion をつなぐ

- **claude.ai のアカウントで Claude Code にログインしている場合**: claude.ai の設定（Settings → Connectors）で Notion をつなぐと、Claude Code からも使えます
- **それ以外**: ターミナルで `claude mcp add --transport http notion https://mcp.notion.com/mcp` を実行し、Claude Code の中で `/mcp` から Notion にログインします

### はじめての設定

はじめて提案したあとに「Notion にも書きますか」と1回だけ聞かれます。「Notion の設定をして」と頼めば、提案の前でも始められます。了承すると、次のように進みます（どれも実行の前に確認があります）。

1. 自分の Notion から「行った店」に当たるデータベースを探して、どれか確かめる
2. 無ければ、「飲み屋探し」というページを作り、その中に「行ったお店」データベースを作るか聞く
3. 「飲み屋候補」データベースを作り、今回の提案を書く
4. 2つのデータベースの URL をプロフィールに書く

Notion を使わない人は、聞かれたときに断れば、以後は聞かれません。

**Notion に書く中身は絞っています**。ホットペッパーグルメ Webサービスの利用規約は、API の結果を第三者のデータベースに複製保存することを禁じています。そのため、書くのは店名・駅・リンク・照合の要約（Claude が店ページや口コミを読んでまとめたもの）・確かめた日付・自分の評価だけで、API の項目（予算・アクセス・営業時間の文面、座標など）はそのまま書きません。店の情報は変わるので、行く前にリンク先で確かめてください。

データベースの列や手順の詳細: [skills/find-izakaya/references/notion.md](skills/find-izakaya/references/notion.md)

## プロフィールでできるカスタマイズ

`~/.claude/yapi-skills/profile.md` の `## izakaya-finder` の節に書きます。

```markdown
## izakaya-finder

- よく使う駅: 〇〇駅、△△駅
- いつもの人数: 2人
- いつもの予算: 1人 3,000〜5,000円
- 喫煙: 完全禁煙
- 個室: あれば嬉しい
- 好きなジャンル・お酒: 日本酒、焼き鳥
- 苦手なもの: 立ち飲み
- 出したくない店: 
- 行った店: 
- Notion の候補データベース: （スキルが作って書く）
- Notion の行った店データベース: （任意）
- 除外する評価: ★2以下
```

ひな形: [skills/find-izakaya/references/profile-section.md](skills/find-izakaya/references/profile-section.md)

## スクリプトを単体で使う

```bash
# 予算コードとジャンルコードの一覧
python skills/find-izakaya/scripts/hotpepper_search.py masters

# 駅名で探す（個室あり・禁煙席あり・徒歩10分以内）。駅名は「駅」を付けずに書く
python skills/find-izakaya/scripts/hotpepper_search.py search --keyword "〇〇" --station "〇〇" --private-room --non-smoking --max-walk 10
```

## API とデータの扱い

- 店の情報は [ホットペッパーグルメ Webサービス](http://webservice.recruit.co.jp/) の API から取っています。利用条件に従い、提案の末尾に「Powered by ホットペッパーグルメ Webサービス」を表示します
- API の結果はファイルに保存しません。Notion に書くときも API の項目はそのまま書きません（上の「Notion に書く」）
- 地図は Google マップのリンクだけを出します（店の場所、駅からの徒歩ルート、全候補を1枚で見るルート）。Google マップの API は使わないので、キーは要りません
- API を使う人それぞれが自分のキーを登録し、[利用規約](https://cdn.p.recruit.co.jp/terms/rws-t-1001/index.html) を確かめてください

## claude.ai のプロジェクトで使う（チャット版）

スマホから使いたいときなど、claude.ai のプロジェクトでも同じ探し方ができます。API は使わず、Web 検索だけで照合する版です。

1. claude.ai で新しいプロジェクトを作り、[claude-ai-project/instructions.md](claude-ai-project/instructions.md) の中身をプロジェクトの指示（カスタム指示）に貼ります
2. プロジェクトのナレッジに次の3つを入れます
   - [knowledge/sites.md](claude-ai-project/knowledge/sites.md) — サイトごとの見方
   - [knowledge/output-example.md](claude-ai-project/knowledge/output-example.md) — 出力の見本
   - [knowledge/my-notes-template.md](claude-ai-project/knowledge/my-notes-template.md) — 自分メモ。**自分用に書き換えてから**入れます（よく使う駅、いつもの条件、行った店）
3. Web 検索をオンにして、「〇〇駅で飲める店を探して」と頼みます

Claude Code 版との違い:

| | Claude Code 版（このスキル） | チャット版 |
|---|---|---|
| 候補の集め方 | API で個室・禁煙・予算を機械的に絞る | Web 検索 |
| 条件の記憶 | プロフィール | ナレッジの自分メモ |
| Notion | 候補データベースを作って書く。行った店で外し、評価を移す | コネクタをつないでいれば同じことをする（データベースは自分メモに名前を書いておく） |
