---
name: vba-review
description: VBAコード（.cls/.bas）をナレッジベース（docs/VBA注意事項.md）のチェックリストでレビューするスキル。実装完了後や修正後に使用する。手順の本体は ~/.claude/skills/vba-review/SKILL.md。
---

# vba-review｜VBAコードレビュー（案内）

手順の本体は **`C:\Users\kageyama\.claude\skills\vba-review\SKILL.md`** にある。そのファイルを読んで、その手順どおりにレビューすること。

- 本体には、ナレッジベース（`docs/VBA注意事項.md`）の A〜D の適用判定・品質最低基準（Option Explicit ほか5項目）・報告の形・
  新しい落とし穴を見つけたときの vba-knowledge-update への追記提案まで、すべて書いてある
- ここに手順を書き写さない（2か所に書くと片方だけ直されてずれていくため、2026-12-04 に本体へ一本化した）
- 本体のファイルが読めない環境では、`docs/VBA注意事項.md` の目次 A〜D をチェックリストとして使い、
  🔴 要修正／🟡 要確認／✅ 問題なし の3段で報告し、修正するかはユーザーに確認する
