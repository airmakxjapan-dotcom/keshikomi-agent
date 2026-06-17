# 消し込みAIエージェント

原価対比表（Excel）と調達部データを照合し、未消し込みの調達案件を自動検出するWebアプリ＋エージェントです。

## ファイル構成

| ファイル | 説明 |
|---|---|
| `index.html` | ブラウザで動くメインアプリ（スタンドアローン） |
| `demo_run.py` | デモ用スクリプト（自動実行） |
| `keshikomi_agent.py` | コアロジック |
| `check_excel.py` / `check_excel2.py` | Excelチェックユーティリティ |
| `_libs/` | 依存ライブラリ（fflate, xlsx.js） |

## 使い方

### ブラウザアプリ（推奨）

1. `index.html` をブラウザで開く  
   または → [Netlifyで開く](https://gregarious-gecko-5caa0d.netlify.app)
2. STEP1: 原価対比消込 Excelを挿入し、整理科目・細目を選択
3. STEP2: 調達部データを挿入
4. STEP3: 「照合実行」でAIが自動照合

### Pythonスクリプト

```bash
pip install openpyxl pandas
python demo_run.py
```

## 主な機能

- **自動スコープ拡張**: SD+AG が混在する見積比較表を自動検出して照合対象に追加
- **2段階ベンダーフィルター**: 
  - ①連番在圏率（分割発注対応）
  - ②金額比較フォールバック
- **分割発注対応**: 共有連番を持つ複数ベンダーを正しく識別
- **消し込み結果エクスポート**: Excelファイルに出力

## 開発

ブラウザアプリは `index.html` 単体で動作します（外部サーバー不要）。  
ライブラリは `_libs/` にバンドル済みです。
