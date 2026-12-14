import './style.css';
import { ModuleManager } from 'igniteui-webcomponents-core';
import { IgcExcelModule, Workbook, WorkbookFormat, WorksheetImage } from 'igniteui-webcomponents-excel';
import { IgcSpreadsheetComponent, IgcSpreadsheetModule } from 'igniteui-webcomponents-spreadsheet';

ModuleManager.register(IgcExcelModule, IgcSpreadsheetModule);

/** 96 DPI における 1 CSS ピクセルあたりの twip 数（1 インチ = 1440 twip = 96 px）。 */
const TWIPS_PER_PIXEL = 15;
/** src/assets/Penguins.jpg の原寸サイズ。 */
const PENGUINS_SIZE = { width: 103, height: 77 } as const;
/** 画像の URL。new URL(..., import.meta.url) は標準構文で、主要なバンドラーがアセットとして解決します。 */
const PENGUINS_URL = new URL('./assets/Penguins.jpg', import.meta.url);

/**
 * 画像を取得し、base64 形式の data URL（例: "data:image/jpeg;base64,/9j/4AAQ..."）に変換します。
 *
 * WorksheetImage のコンストラクタで画像を指定する公開 API は `new WorksheetImage(image: string)` のみで、
 * 引数には base64 エンコードされた data URL を渡す必要があります。
 * 通常の URL・Blob・バイト配列は直接受け付けず、"data:" で始まらない、";base64" を含まない、
 * またはメディアタイプ（image/jpeg など）がない文字列を渡すと ArgumentException が発生します。
 * なお、対応するメディアタイプは image/png・image/jpeg・image/gif・image/bmp・image/tiff・image/emf・image/wmf などです。
 */
async function fetchAsDataUrl(url: string | URL): Promise<string> {
  const response = await fetch(url);
  if (!response.ok) {
    throw new Error(`画像の取得に失敗しました: ${response.status} ${url}`);
  }
  const blob = await response.blob();
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as string);
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(blob);
  });
}

async function createWorkbook(): Promise<Workbook> {
  const workbook = new Workbook(WorkbookFormat.Excel2007);
  const worksheet = workbook.worksheets().add('Sheet1');

  // WorksheetImage には base64 の data URL が必要なため、取得した画像を変換してから渡します。
  const penguinsDataUrl = await fetchAsDataUrl(PENGUINS_URL);
  const image = new WorksheetImage(penguinsDataUrl);

  // 画像を原寸のままセル B2 付近に配置します。
  image.setBoundsInTwips(worksheet, {
    left: 64 * TWIPS_PER_PIXEL,
    top: 20 * TWIPS_PER_PIXEL,
    width: PENGUINS_SIZE.width * TWIPS_PER_PIXEL,
    height: PENGUINS_SIZE.height * TWIPS_PER_PIXEL,
  });
  worksheet.shapes().add(image);

  return workbook;
}

const spreadsheet = document.querySelector<IgcSpreadsheetComponent>('#spreadsheet')!;

createWorkbook()
  .then((workbook) => {
    spreadsheet.workbook = workbook;
  })
  .catch((error: unknown) => {
    console.error('ワークブックの作成に失敗しました。', error);
  });
