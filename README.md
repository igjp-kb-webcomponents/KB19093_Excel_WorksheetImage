# Excel ライブラリ – ワークシートに画像を挿入したい

Ignite UI for Web Components の Excel ライブラリで、ワークシートに画像を挿入するサンプルです。
`WorksheetImage` のコンストラクタには base64 形式の data URL を渡す必要があるため、画像ファイルを `fetch` で取得し、`FileReader.readAsDataURL` で data URL に変換してから渡します。
作成した画像は `setBoundsInTwips` で位置とサイズを twip 単位で指定し、`worksheet.shapes().add` でワークシートに追加します。結果は Spreadsheet コンポーネントで表示します。

詳しい解説は、KB 記事「[Excel ライブラリ – ワークシートに画像を挿入したい](https://kb.jp.infragistics.com/?p=19093)」を参照してください。

## ポイント

- [src/main.ts](src/main.ts): 画像を data URL に変換し、`WorksheetImage` を作成して位置とサイズを設定し、ワークシートに追加します。作成したワークブックを Spreadsheet の `workbook` プロパティに設定して表示します。
- [index.html](index.html): 結果を表示する `<igc-spreadsheet>` を配置します。
- [src/assets/Penguins.jpg](src/assets/Penguins.jpg): 挿入するサンプル画像です。

## 実行方法

Node.js が必要です。サンプルのフォルダで、次のコマンドを実行します。

```powershell
npm ci
npm run dev
```

## ライセンス

このリポジトリは Unlicense で公開されています。詳細は [LICENSE](LICENSE) を参照してください。
