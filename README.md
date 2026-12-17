# Quotation-Work-Automation-System

<!-- SECTION:ORG_GOVERNANCE_START (共通ガバナンス領域：直接編集厳禁・ADM-PS-OrgManagement-strict同期対象) -->
<details>
<summary>📘 組織標準ガイドライン・正本ドキュメント（1.2系／クリックして展開）</summary>

本リポジトリは組織標準ガイドライン（1.2系・個人アカウント適応版）準拠の AI 協調型開発リポジトリです（利用AIは所有者が許可したものに限る。機密情報・認証情報を未許可の外部AIへ入力しない）。

- **正本ドキュメント:** [`AGENTS.md`](AGENTS.md)（開発フロー・合意ゲート・変更権限境界） / [`TECH_STACK.md`](TECH_STACK.md)（技術標準・命名規則） / [`SECURITY.md`](SECURITY.md)（脆弱性窓口・禁止事項） / [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md)（設計・復旧手順） / [`docs/adr/`](docs/adr/)（設計判断記録）
- **開発・PR基本ルール:** `main` 直接プッシュ禁止。作業ブランチから PR を起票し、単体テスト同時作成・CI合格・担当者による正確性保証のうえ Squash マージ（通常ルート＝所有者確認／厳格ルート＝所有者の明示承認必須）。
- **編集境界・初期設定:** 本セクション（`ORG_GOVERNANCE`）の直接編集は禁止。案件固有の記述は下段 `PROJECT_CUSTOM` のみ編集すること（`ADM-PS-OrgManagement-strict` からの新規立ち上げ時は初期セットアップPRで `.github/CODEOWNERS` の先頭 `*` 保護行を解除する）。

</details>
<!-- SECTION:ORG_GOVERNANCE_END -->

<!-- SECTION:PROJECT_CUSTOM_START (プロジェクト個別領域：案件ごとに自由に編集) -->
Power Apps Code Apps・Dataverse・Power Automate・Copilot Studio を **VS Code + GitHub Copilot** で開発するための、実践的な開発標準リポジトリです。

[![VS Code で開く](https://img.shields.io/badge/VS%20Code%E3%81%A7%E9%96%8B%E3%81%8F-007ACC?style=for-the-badge&logo=visual-studio-code&logoColor=white)](https://vscode.dev/github/geekfujiwara/CodeAppsDevelopmentStandard)
[![GitHub Copilot](https://img.shields.io/badge/GitHub%20Copilot-対応-blueviolet?style=for-the-badge&logo=github)](https://github.com/features/copilot)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg?style=for-the-badge)](./LICENSE)

---

## このリポジトリで提供するもの

- Power Platform 向けコードファースト開発標準（`docs/`）
- GitHub Copilot 用のカスタムエージェント / スキル（`.github/`）
- Code Apps のスターター UI コンポーネント（`src/components/`）
- Power Automate / Copilot Studio 連携の実装パターン
- `.env.example` を含むプロジェクト初期化テンプレート

> [!TIP]
> サンプル実装はあくまでリファレンスです。業務要件に合わせて `src/pages/` やスキル内スクリプトを置き換えて利用してください。

---

## 目次

- [クイックスタート](#クイックスタート)
- [カスタムエージェント前提の利用方法](#カスタムエージェント前提の利用方法)
- [リポジトリ構成](#リポジトリ構成)
- [主要ドキュメント](#主要ドキュメント)
- [GitHub Copilot 活用](#github-copilot-活用)
- [ライセンス](#ライセンス)

---

## クイックスタート

```bash
git clone https://github.com/geekfujiwara/CodeAppsDevelopmentStandard . && npm install
```

> [!NOTE]
> `.` へ clone するため、空ディレクトリで実行してください。既存ファイルがある場所で実行すると上書きリスクがあります。

セットアップ後は、GitHub Copilot のカスタムエージェントに「実現したいこと」をそのまま伝えて開発を進めます。

---

## カスタムエージェント前提の利用方法

- この開発標準の実装・運用ルールは、GitHub Copilot カスタムエージェントのスキル（`.github/skills/`）に定義されています。
- 利用者は手順書を読み込んで操作するのではなく、カスタムエージェントに要件を伝えて進める前提です。
- チャット入力例 （バッククオート不要）: @GeekPowerCode 在庫管理アプリを Dataverse + Code Apps で作りたい

---

## リポジトリ構成

```text
.
├── .github/
│   ├── agents/                      # Copilot カスタムエージェント定義
│   └── skills/                      # 各開発フェーズ向けスキル
├── docs/                            # 開発標準ドキュメント
├── src/
│   ├── components/                  # 再利用 UI コンポーネント
│   ├── pages/                       # サンプルページ実装
│   ├── providers/                   # Context / Provider 群
│   ├── hooks/                       # カスタムフック
│   ├── lib/                         # 共通ユーティリティ
│   └── types/                       # 型定義
├── plugins/                         # Power Apps Vite プラグイン
├── styles/                          # Tailwind スタイル
├── .env.example                     # 環境変数テンプレート
├── SAMPLES.md                       # サンプル実装の置き換えガイド
└── README.md
```

---

## 主要ドキュメント

- [docs/POWER_PLATFORM_DEVELOPMENT_STANDARD.md](./docs/POWER_PLATFORM_DEVELOPMENT_STANDARD.md)
- [docs/DATAVERSE_GUIDE.md](./docs/DATAVERSE_GUIDE.md)
- [docs/CONNECTOR_REFERENCE.md](./docs/CONNECTOR_REFERENCE.md)
- [docs/ADVANCED_PATTERNS.md](./docs/ADVANCED_PATTERNS.md)
- [SAMPLES.md](./SAMPLES.md)

---

## GitHub Copilot 活用

- VS Code で開くと `.github/agents/` と `.github/skills/` が認識されます
- `@GeekPowerCode` に実現したい内容を伝えるだけで、必要なスキルが選択されて開発タスクを進められます
- このリポジトリの開発標準はスキルとして定義済みのため、マニュアル手順ベースではなくエージェント駆動で利用します

---

## ライセンス

MIT License。詳細は [LICENSE](./LICENSE) を参照してください。

---

## フィードバック

- Issues: https://github.com/geekfujiwara/CodeAppsDevelopmentStandard/issues
- X: https://twitter.com/geekfujiwara
> 命名規則の例外: 既存リポジトリ名 `Quotation-Work-Automation-System` は改名しない（デプロイ・リンク破壊回避）。公開範囲も所有者の決定を維持する。
<!-- SECTION:PROJECT_CUSTOM_END -->
