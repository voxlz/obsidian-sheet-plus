import type { App, TFile } from 'obsidian'
import { FuzzySuggestModal } from 'obsidian'
import type { ColumnOption } from './external-source'
import { t } from '../../lang/helpers'

/** Native Obsidian fuzzy picker so the file and column are chosen, not typed. */
export class SheetFilePicker extends FuzzySuggestModal<TFile> {
  private readonly options: TFile[]
  private readonly onPick: (file: TFile) => void

  constructor(app: App, options: TFile[], placeholder: string, onPick: (file: TFile) => void) {
    super(app)
    this.options = options
    this.onPick = onPick
    this.setPlaceholder(placeholder)
  }

  getItems(): TFile[] {
    return this.options
  }

  getItemText(file: TFile): string {
    return file.path
  }

  onChooseItem(file: TFile): void {
    this.onPick(file)
  }
}

export class ColumnPicker extends FuzzySuggestModal<ColumnOption> {
  private readonly options: ColumnOption[]
  private readonly onPick: (option: ColumnOption) => void

  constructor(app: App, options: ColumnOption[], placeholder: string, onPick: (option: ColumnOption) => void) {
    super(app)
    this.options = options
    this.onPick = onPick
    this.setPlaceholder(placeholder)
  }

  getItems(): ColumnOption[] {
    return this.options
  }

  getItemText(option: ColumnOption): string {
    if (option.kind === 'sheetNames') {
      return `${t('CROSS_FILE_SHEET_NAMES')} — ${option.values.length} names`
    }

    const header = option.header ? ` (${option.header})` : ''
    return `${option.sheetName} · ${option.columnLetter}${header} — ${option.values.length} values`
  }

  onChooseItem(option: ColumnOption): void {
    this.onPick(option)
  }
}
