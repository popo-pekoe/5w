# Project Instructions

## 役割分担とオーケストレーション方針

Claude CodeとCodexは利用量に制限があるため、実作業（コードの生成・修正そのものを細かく実行する作業）は基本的にOrnithへ細分化して依頼し、Claude CodeとCodexは「頭」として設計・指示・検証に専念すること。

- **Claude CodeとCodexを「頭」とする2層構成。** どちらか一方がその時々のオーケストレーション（作業の分解・Ornithへの指示・とりまとめ）を担当する。
- **オーケストレーション担当でない方の頭は、コード検証担当のsubagentとして動く。** 例: Claude Codeがオーケストレーションを担当するときはCodexがsubagentとしてコード検証（レビュー）を担当する。逆にCodexがオーケストレーションを担当するときはClaude Codeが検証担当のsubagentとなる。
- **複雑な編集や、Ornithで解決できない場合は、もう片方の頭に依頼する。** 対象は次のいずれか: 編集が複雑・リスクが高い、Ornithから反応が返らない、Ornithが同じ内容を繰り返すループに陥る、Ornithでは問題が解決しない。これらの場合、オーケストレーション担当はOrnithに再度投げるのではなく、もう片方の頭（Codexまたは Claude Code）にコード編集そのものを依頼すること。
- **Ornithは同時に2体まで起動して依頼してよい。**
- 各ツールの具体的な呼び出し方法は、本ファイル内の「Local coding worker」「Codexをサブエージェントとして利用する」「Codex側からClaude Codeをサブエージェントとして呼び出す場合」を参照。

## バージョン管理ルール

- コードにバージョン表記があることを確認する。
- コードを編集したら、バージョンを0.01加算する。
- バージョンは、コード先頭付近とトップ画面の片隅の両方に表記する。

## Local coding worker

A local coding worker is available through:

```bash
ornith-worker "<prompt>"
```

It runs Ornith-1.5-9B Q4_K_M locally through Ollama.

Use Ornith when useful for:

- independent code review
- bug hunting
- implementation suggestions
- parallel investigation
- second opinions on non-trivial changes

Rules:

- Ornith does not automatically know the repository contents.
- Include all necessary source code, filenames, error messages, and context in the prompt.
- Treat Ornith's output as advisory.
- Verify its conclusions before applying changes.
- Prefer Claude or Codex for final architectural decisions.
- Do not invoke Ornith for trivial tasks where direct inspection is faster.

## Ornith呼び出しの実践知見（失敗から学んだ運用ルール）

2,400行超のJSファイル全体を一度にプロンプトへ渡したところ、Ornithの応答が同じ段落を50回以上繰り返すループに陥り、コンテキスト上限で強制終了し、依頼した4項目中1項目しか完了しなかった。この失敗を踏まえ、以降Ornithに依頼する際は次を守ること。

- **大きな入力をそのまま丸ごと渡さない。** ファイル全体ではなく、レビュー対象を絞る（例: 修正のレビューなら全文ではなく `git diff` のみ、新規コードのレビューなら本質的なロジック部分のみを渡し、純粋なデータ配列などはコメントで要約して省略する）。
- **出力形式をプロンプトで明示的に制約する。** 「最終回答は簡潔な箇条書きのみ」「同じ内容を繰り返さない」「各セクション最大5項目まで」を明記すると、暴走的な繰り返し出力を防げる。
- **Ollama API呼び出し時の推奨オプション:** `repeat_penalty: 1.3` 程度、`repeat_last_n: 256` 程度を指定して繰り返しループを抑制する。`num_ctx` は入力量に見合うだけ確保しつつ、`num_predict` にも上限を設け、万一ループしても暴走・長時間化しないようにする。
- **それでも大きい場合は分割して依頼する。** 「バグ・可読性・改善案・複雑さ」を一度に全部聞くのではなく、入力が大きい場合はセクションごとに分けて依頼する方が完走率が高い。

## Codexをサブエージェントとして利用する

Codexは`codex`という単体コマンドとしてPATHには入っていないが、VSCode拡張機能「openai.chatgpt」に実行ファイルが同梱されており、フルパスを直接叩けば動作する（認証・設定は`~/.codex/`に既存）。

```bash
CODEX_BIN=$(ls -d ~/.vscode/extensions/openai.chatgpt-*-darwin-arm64/bin/macos-aarch64/codex 2>/dev/null | sort -V | tail -1)
"$CODEX_BIN" exec --sandbox read-only "<prompt>"          # 非対話的に質問・レビューさせる
"$CODEX_BIN" exec --sandbox read-only review              # 現在のリポジトリに対してコードレビューさせる
```

- 拡張機能はバージョンアップで頻繁にディレクトリ名（バージョン番号部分）が変わるため、固定パスを書かずに上記のように`ls -d ... | sort -V | tail -1`で最新版を動的に検出すること。
- デフォルトの`--sandbox`は`workspace-write`のためファイル変更が起こり得る。単なる質問・レビュー目的なら`--sandbox read-only`を明示し、意図しない変更を防ぐこと。
- Ornithと同様、Codexの出力もadvisory（参考意見）として扱い、結論は適用前に検証すること。

## Codex側からClaude Codeをサブエージェントとして呼び出す場合

同様に、Claude Code本体もVSCode拡張機能「anthropic.claude-code」に実行ファイルが同梱されている。

```bash
CLAUDE_BIN=$(ls -d ~/.vscode/extensions/anthropic.claude-code-*-darwin-arm64/resources/native-binary/claude 2>/dev/null | sort -V | tail -1)
"$CLAUDE_BIN" -p "<prompt>"     # -p/--print で非対話的に実行
```

- こちらも拡張機能のバージョンアップでパスが変わるため、`sort -V | tail -1`で最新版を動的に検出すること。
- 上記コマンドで見つからない場合は、Codex自身が同じ手順（`~/.vscode/extensions/`配下を`claude`という名前で探索）でパスを探すこと。

# 5w の仕様と注意点

家族のお出かけ・食事を決める「えらんで！プレゼンター」。詳細な仕様は @overview.md、設定値・取り込み手順・既知の課題は @setting.md を参照。

## 構成
- `index.html` 1ファイル完結のSPA(HTML/CSS/Vanilla JS)。ビルド・パッケージ管理なし。
- データ: Googleフォーム → スプレッドシート → GAS(API補完) → 「ウェブに公開(CSV)」→ `Papa.parse` で読込。HTMLは読み取り専用。
- GASのコードは `gas/Code.gs`(Apps Script側の控え)。実際に動くのはApps Script側。

## 開発・確認
- `index.html`: ビルドなし。ブラウザで開いて確認(CSVはネット経由で取得)。
- GAS: `node gas/test/run.js`(Google側をモックにしたテスト。Nodeのみ・キー不要)。`gas/Code.gs` を直したら実行する。
- 変更したら +0.01 でバージョンを上げる。表記は `index.html` 先頭のコメントと `.version-display` の2か所(詳細は このファイルの「バージョン管理ルール」)。
- 反映は `index.html` をホスティング先に上書きするだけ。

## コードの要点(index.html)
- 状態: `data`(全件) / `currentDisplayData`(表示中) / `currentTab` / `activeLocationFilters` / `showOnlyLiked`。
- 年齢計算は `birthYear`/`birthMonth` のハードコード。`age_limit` 未満はロック表示+スロット対象外。
- スロット(`startSlotSpin`): リール位置リセット → `void offsetHeight` で強制リフロー → 二重 `requestAnimationFrame` で要素追加。この順序は描画最適化回避のため意図的。崩さない。
- リール高さ(JSの `itemHeight*`)・モバイル幅850px はCSSと揃える。
- タブ追加は HTML(`.tab-btn`+CSS色) と GAS と シート/フォームの3箇所セット。
- データはテンプレート文字列で `innerHTML` に入れている(信頼できるシート前提)。

## GASの運用(gas/Code.gs)
- 正本は2つある: Apps Script(実行される方)と `gas/Code.gs`(履歴用の控え)。**修正は両方に反映する**。手動コピペで同期する。
- 先頭のバージョンコメント(`// GAS Version x.xx`)を +0.01 して、両者が揃っているか確認できるようにする。
- 修正案を出すときは「変更箇所の指摘 → ファイル全体」の順で出す(部分コピペは認知負荷が高いため)。
- 公開リポジトリなので、キーの値・個人情報を `gas/` に絶対書かない(キーは `PropertiesService` のみ)。秘密のデバッグ用直書きをコミットしない。万一pushしたら、履歴から消すだけでなくキーを再発行する。
- 列構成(シート1・仕分け共通): A type / B title / C img / D category / E comment / F website / G address / H hide / I map_url / J age_limit / K gtypes / L status / M lat / N lng(仕分けのみ O 登録状態)。GASは列番号で参照する(`COL` 定数)。
- 保存リストの取り込みは3シート・2段階: 取り込み(CSV貼付) →①→ 仕分け(人力で整理) →③→ シート1。入口はメニュー「▶ 取り込みを進める」(作業シートにデータが残っていれば途中とみなし、続きの段階を判定する)。詳細は @setting.md。
- 重複判定は座標の距離 `DUP_DISTANCE_M`(50m)。場所IDが同じ/店名が同じ相手を距離で判定し、座標が不明な同名は保留にする。
- 写真はドライブの `えらんで_写真/<type>` に置く(未使用は `えらんで_写真/未使用`)。既存分の整理はメニュー「🗂 写真をタブ別フォルダに整理」(`organizePhotosByType`)。移動してもファイルIDは変わらないので、画像欄のURLは書き換えない。
- 写真の手動追加はメニュー「🖼 写真を探す」(`openPhotoPicker` → ダイアログ → `findImageCandidates` / `saveSelectedImages`)。画像はドライブに保存してサムネイルURLを画像欄に書く。他サイトの画像を扱うため著作権に注意。
- 6分制限: `TIME_LIMIT_MS` で新しい行への着手を止め、未処理が残る間は続き実行トリガー(1つだけ・自動削除)で再開する。`LockService` で二重実行を防ぐ。
- `status` 列は公開CSVに出る。APIのエラー文(URL・キーが混ざりうる)をシートに書かない(例外の詳細は `console.error` のみ)。

## 守ること
- **APIキー等の秘密を、コード・md・コミットに書かない**(キー名 `MAPS_API_KEY`/`SEARCH_ENGINE_ID` のみ可。値はGASのスクリプトプロパティ)。
- `spreadsheetUrl` は公開CSVのURL。シートに個人情報を入れない。
- スプレッドシートの列順はGASが依存するので変えない(列を足すときは末尾に)。
- 日本語UI(子供向けのひらがな中心の文言)を維持する。

## 既知の課題
`setting.md` の「既知の気になる点」を参照。

