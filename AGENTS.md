# AGENTS.md — 営業進捗ツール

**このファイルは Codex と Claude Code の両方が読みます。**
コードに触る前に、下を最後まで読んでください。

---

## 作業を始める前に（必ず）

```bash
git pull --rebase origin main
```

**Codex と Claude Code が同じリポジトリを同じ日に触ります。** 実際に 2026-12-25 に衝突しました。
`git pull --rebase` を省くと、相手の仕事を上書きするか、やり直しになります。

そのうえで、**ハブ側の引き継ぎメモを読んでください。** 全体の流れはそちらにあります。

```bash
curl -s https://raw.githubusercontent.com/osaka-daisen/daisen-tools/gh-pages/PROGRESS.md   # いまどこまで進んだか
curl -s https://raw.githubusercontent.com/osaka-daisen/daisen-tools/gh-pages/TODO.md       # 次に何をやるか
curl -s https://raw.githubusercontent.com/osaka-daisen/daisen-tools/gh-pages/DESIGN.md     # なぜその作り方にしたか
curl -s https://raw.githubusercontent.com/osaka-daisen/daisen-tools/gh-pages/AGENTS.md     # 共通の作業ルール
```

ブラウザで見るなら https://github.com/osaka-daisen/daisen-tools

---

## このリポジトリ

- **何のツールか**: 訪問先をスマホで登録し、ステータス・金額・今月の実績を見るツール。「新しくオープンする店」の一覧もここです。
- **公開先**: https://osaka-daisen.github.io/daisen-sales-tracker/
- **公開ブランチ**: `main`
- 構成: `index.html` 1枚。ビルドなし。**これは意図的です**（環境構築なしで誰でも触れるように）

---

## 落とし穴

- **裏方のGASはコンテナバインド型で、`clasp list-scripts` にもDrive検索にも出てきません。**scriptId は `1NkgQNZQb6r0v4ZoNZp0DeeWoPtJSPsgsVdChjmMVWJ0mjFnhLzmsnsFH`、デプロイIDは `AKfycbwCj0_D5aY16qMa9UvgousZ3gCm6f5ov59rcHYbbKXev3N1ihiqIaVqH7MbqQpgxrbkSg` です
- **デプロイIDを新規発行しないこと。**URLが変わります。`clasp update-deployment -V <n> <既存ID>` を使ってください
- 食べログ新規店のデータは、シートの**174枚目「全データ統合」にしか新しい店が入りません**。日付タブ（`取得_M月D日`）だけを読むと0件になります。2026-12-24にこれで0件表示のバグが出ました
- 食べログの収集は**木村氏のPCのタスクスケジューラ**で毎朝6:15に動いています（GitHub Actionsは403で止まったため無効化済み）
- 詳しい経緯は `CODEX_引き継ぎ_営業進捗ツール_20261225.md`（木村氏のPCの `Downloads\\ckude\\`）にあります

---

## 作業の区切りごとに（必ず）

1. commit して **`git push origin HEAD:main`**
2. ハブの `PROGRESS.md` に**やったことと確認結果**を追記する
   （`daisen-tools` を clone して追記 → push）
3. 気づいた課題は ハブの `TODO.md` に足す

**全部終わってから書くのでは間に合いません。** 途中で中断されても次の担当が続けられるようにしてください。

---

## 人間に確認すること

- 顧客名・電話番号・金額を新しく画面に出すとき
- 公開されるファイルを増やすとき（社内向けでも、URLを知っていれば誰でも読めます）
- 契約書・届出の**文面**を変えるとき（法的な意味が変わります）
