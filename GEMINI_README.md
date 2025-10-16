# Gemini API 統合ガイド（ライブラリ版）

このプロジェクトでGemini APIをライブラリ経由で安全に使用する方法を説明します。

## 📊 対象スプレッドシート

https://docs.google.com/spreadsheets/d/15p1uQsfIz7WR6k_0yjLW9EqMJXTIgBBWaSRZXitjmsA/edit?gid=0#gid=0

## 🔒 セキュリティアーキテクチャ

```
┌────────────────────────────────────────┐
│ Gemini API Key Manager                 │
│ (管理者専用プロジェクト)                │
│                                        │
│ - APIキーを安全に保管                  │
│ - Script Propertiesに暗号化保存        │
│ - ライブラリとして公開                 │
└────────────────────────────────────────┘
                ↓ ライブラリ参照
┌────────────────────────────────────────┐
│ ad-task-aggregator                     │
│ (このプロジェクト・社内共有)          │
│                                        │
│ - ライブラリ経由でGemini機能を使用     │
│ - APIキーは見えない・変更できない      │
│ - 利用者は機能を実行するのみ           │
└────────────────────────────────────────┘
```

## 📋 前提条件

### 管理者が行うこと（1回のみ）

1. **Gemini API Key Manager**プロジェクトを作成
2. APIキーを設定
3. ライブラリとして公開
4. スクリプトIDを利用側プロジェクトに追加

### 利用者ができること

- カスタムメニューからGemini機能を実行
- APIキーは不要（見えない・設定不要）

## 🚀 セットアップ手順（管理者用）

### ステップ1: 管理者専用プロジェクトを作成

#### 方法A: ローカルから（clasp使用）

```bash
cd /Users/nozawa.hidekazu/_works/gemini-api-library
clasp create --type standalone --title "Gemini API Key Manager"
clasp push
```

#### 方法B: Web上で直接作成

1. [Google Apps Script](https://script.google.com/) にアクセス
2. 「新しいプロジェクト」をクリック
3. プロジェクト名を `Gemini API Key Manager` に変更
4. `/gemini-api-library/GeminiApiKeyManager.js` の内容をコピー&ペースト
5. `appsscript.json` も同様にコピー

### ステップ2: Gemini APIキーを取得

1. [Google AI Studio](https://aistudio.google.com/app/apikey) にアクセス
2. Googleアカウントでログイン
3. 「**Create API Key**」をクリック
4. 表示されたAPI Keyをコピー

### ステップ3: APIキーを設定

1. スクリプトエディタで「実行」→「onOpen」を選択して実行
2. 権限を許可
3. 新しいスプレッドシートを作成（テスト用）
4. スプレッドシートをリロード
5. カスタムメニュー「🔑 Gemini API管理」→「APIキーを設定」
6. コピーしたAPI Keyを入力
7. 「接続テスト」で動作確認

### ステップ4: ライブラリとして公開

1. スクリプトエディタで「デプロイ」→「新しいデプロイ」
2. 「種類の選択」→「ライブラリ」
3. 説明: `Gemini API Key Manager`
4. 「デプロイ」をクリック
5. **スクリプトID**をコピー（例: `1abc...xyz`）

### ステップ5: アクセス権限を設定

1. 「デプロイ」→「デプロイを管理」
2. 作成したデプロイをクリック
3. 「このデプロイにアクセスできるユーザー」→「**組織内のユーザーのみ**」
4. 「保存」

### ステップ6: 利用側プロジェクトにライブラリを追加

1. このプロジェクト（ad-task-aggregator）のスクリプトエディタを開く
2. 左メニュー「ライブラリ」→「**+**」
3. **スクリプトID**を入力（ステップ4でコピーしたもの）
4. バージョン: **最新**
5. 識別子: `GeminiApiLibrary`
6. 「追加」

## ✅ セットアップ完了の確認

利用側プロジェクト（ad-task-aggregator）で：

1. スプレッドシートを開く
2. カスタムメニューに「**🤖 Gemini活用**」が表示される
3. 「📊 選択シートのフォルダ構造分析」を実行できる
4. **「🤖 Gemini設定」メニューは表示されない**（正常）

## 💡 使い方（利用者用）

### フォルダ構造分析

1. 分析したい`○○_Drive`シートを開く
2. カスタムメニュー「🤖 Gemini活用」→「📊 選択シートのフォルダ構造分析」
3. 分析結果が新しいシートに出力される

### スクリプトから使用（開発者向け）

```javascript
// テキスト生成
function example1() {
  const response = GeminiApiLibrary.generateText('こんにちは！');
  Logger.log(response);
}

// オプション付き
function example2() {
  const response = GeminiApiLibrary.generateText(
    'クリエイティブな物語を書いて',
    {
      temperature: 1.0,
      maxOutputTokens: 1000
    }
  );
  Logger.log(response);
}

// JSON生成
function example3() {
  const jsonData = GeminiApiLibrary.generateJSON(
    '3つのユーザープロファイルを含むJSON配列を作成'
  );
  Logger.log(JSON.stringify(jsonData, null, 2));
}

// ステータス確認
function checkStatus() {
  const status = GeminiApiLibrary.getStatus();
  Logger.log(status);
  // { version: '1.0.0', apiKeyConfigured: true, ready: true }
}
```

## 🔧 管理者向け：メンテナンス

### APIキーの確認

管理者専用プロジェクトで：

```
🔑 Gemini API管理 → APIキーを確認
```

### APIキーの更新

```
🔑 Gemini API管理 → APIキーを設定
```

### 接続テスト

```
🔑 Gemini API管理 → 接続テスト
```

### ライブラリのバージョン更新

1. 管理者専用プロジェクトでコードを修正
2. 「デプロイ」→「デプロイを管理」
3. 該当デプロイの「編集」→「新しいバージョン」
4. 説明を入力（例: "v1.1.0: バグ修正"）
5. 「バージョンを作成」

利用側プロジェクトで：

1. 「ライブラリ」→ `GeminiApiLibrary` の設定
2. バージョンを最新に変更
3. 「保存」

## 📊 ライブラリ公開API

### generateText(prompt, options)

テキストを生成します。

**パラメータ:**
- `prompt` (string): プロンプト
- `options` (object): オプション
  - `temperature` (number): 0.0-1.0 (デフォルト: 0.7)
  - `maxOutputTokens` (number): 最大トークン数 (デフォルト: 2048)
  - `topP` (number): 0.0-1.0 (デフォルト: 0.95)
  - `topK` (number): 候補数 (デフォルト: 40)
  - `model` (string): モデル名 (デフォルト: 'gemini-1.5-pro')

**戻り値:** (string) 生成されたテキスト

### chat(messages, options)

チャット形式で対話します。

**パラメータ:**
- `messages` (array): メッセージ履歴
  ```javascript
  [
    { role: 'user', text: 'こんにちは' },
    { role: 'model', text: 'こんにちは！' },
    { role: 'user', text: '質問...' }
  ]
  ```
- `options` (object): オプション（generateTextと同じ）

**戻り値:** (string) 生成されたレスポンス

### generateJSON(prompt, options)

JSON形式で生成します。

**パラメータ:**
- `prompt` (string): プロンプト
- `options` (object): オプション

**戻り値:** (object) パースされたJSONオブジェクト

### generateBatch(prompts, options)

複数のプロンプトを一括処理します。

**パラメータ:**
- `prompts` (array): プロンプトの配列
- `options` (object): オプション

**戻り値:** (array) 生成されたテキストの配列

### getVersion()

ライブラリバージョンを取得します。

**戻り値:** (string) バージョン

### getStatus()

ライブラリ状態を取得します。

**戻り値:** (object) ステータス情報
```javascript
{
  version: '1.0.0',
  apiKeyConfigured: true,  // APIキーが設定されているか
  ready: true              // 利用可能か
}
```

## 🔍 実装済みユースケース

### 1. ファイル名からカテゴリ分類

```javascript
const category = classifyFileByName('banner_design.psd');
Logger.log(category); // → デザインファイル
```

### 2. チケット内容要約

```javascript
const summary = generateTaskSummary(
  'サラナ_CR制作_FB_0106',
  '上条さん サンスターの「緑でサラナ」のCR修正を...'
);
Logger.log(summary); // → サンスター「緑でサラナ」のFacebook向けCR動画制作依頼
```

### 3. フォルダ構造分析

```javascript
analyzeFolderStructureForActiveSheet();
// 選択中の○○_Driveシートを分析し、レポートを生成
```

## ⚠️ トラブルシューティング

### ❌ エラー: "Gemini API Key is not configured"

**原因**: 管理者専用プロジェクトでAPIキーが未設定

**解決**: 管理者が以下を実行
1. 管理者専用プロジェクトを開く
2. 「🔑 Gemini API管理」→「APIキーを設定」

### ❌ エラー: "ReferenceError: GeminiApiLibrary is not defined"

**原因**: ライブラリが正しく追加されていない

**解決**:
1. スクリプトエディタで「ライブラリ」を確認
2. `GeminiApiLibrary` が存在し、識別子が正しいか確認
3. なければ、セットアップ手順のステップ6を実行

### ❌ エラー: "You do not have permission to call ..."

**原因**: ライブラリのアクセス権限設定

**解決**: 管理者が以下を実行
1. 管理者専用プロジェクトで「デプロイ」→「デプロイを管理」
2. アクセス権限を「**組織内のユーザーのみ**」に変更

### ❌ カスタムメニューに「🤖 Gemini設定」が表示される

**原因**: 古い実装ファイル（GeminiSetup.js）が残っている

**解決**: 
1. スクリプトエディタで `GeminiSetup.js` を削除
2. `GeminiClient.js` も削除
3. `clasp push` でデプロイ

## 🛡️ セキュリティの仕組み

### なぜAPIキーが見えないのか？

1. **Script Propertiesの分離**
   - APIキーは**管理者専用プロジェクト**のScript Propertiesに保存
   - 利用側プロジェクトからは直接アクセス不可

2. **ライブラリの仕組み**
   - ライブラリは関数のみを公開
   - 内部の変数やプロパティは非公開

3. **アクセス制御**
   - 管理者専用プロジェクトの編集権限は管理者のみ
   - 利用者はライブラリ経由の実行のみ可能

### 誰が何にアクセスできるか？

| ユーザー | 管理者専用PJ | ad-task-aggregator | APIキー |
|---------|-------------|-------------------|---------|
| **管理者** | 編集可 | 編集可 | 閲覧・変更可 |
| **利用者** | アクセス不可 | 閲覧・実行可 | アクセス不可 |

## 📚 関連ドキュメント

- `/gemini-api-library/README.md` - 管理者専用プロジェクトの詳細
- [Google Apps Script ライブラリ公式ドキュメント](https://developers.google.com/apps-script/guides/libraries)
- [Gemini API公式ドキュメント](https://ai.google.dev/gemini-api/docs)

## 📝 FAQ

**Q: APIキーの料金は誰が負担しますか？**
A: 管理者がGoogle AI Studioで設定したアカウント（会社アカウント）が負担します。

**Q: 利用者が勝手にAPIを大量に呼び出すことはできますか？**
A: カスタムメニューから実行できる機能のみ使用可能です。無制限の実行はできません。

**Q: ライブラリを更新したら利用者側も更新が必要ですか？**
A: はい。利用者側で「ライブラリ」→「バージョン更新」が必要です。

**Q: 管理者が退職した場合はどうなりますか？**
A: 別の管理者が管理者専用プロジェクトの編集権限を引き継ぐ必要があります。

**Q: 社外の人にこのスプレッドシートを共有しても大丈夫ですか？**
A: ライブラリのアクセス権限を「組織内のユーザーのみ」に設定していれば、社外の人はGemini機能を使用できません（エラーになります）。

---

**重要**: 
- このアーキテクチャは**社内利用**を想定しています
- APIキーは管理者のみが管理し、定期的にローテーションしてください
- 利用状況をモニタリングし、異常な使用があれば調査してください
