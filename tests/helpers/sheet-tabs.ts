import { fireEvent, type RenderResult } from '@testing-library/react'

/** Clicks the worksheet tab named `name` (`screen` or a render result). The click is synchronous, so callers inside `act` or `startTransition` keep their timing. */
export async function chooseSheet(ui: Pick<RenderResult, 'getByRole'>, name: string): Promise<void> {
  fireEvent.click(ui.getByRole('tab', { name }))
}

/** The worksheet tab for a sheet id (the tab's `data-sheet-id`), for tests that hold ids rather than names. */
export function sheetTab(ui: Pick<RenderResult, 'getAllByRole'>, id: string): HTMLElement {
  const tab = ui.getAllByRole('tab').find(el => el.dataset.sheetId === id)
  if (!tab) throw new Error(`no worksheet tab for sheet id ${id}`)
  return tab
}

/** Clicks the worksheet tab for a sheet id, synchronously like `chooseSheet`. */
export function chooseSheetId(ui: Pick<RenderResult, 'getAllByRole'>, id: string): void {
  fireEvent.click(sheetTab(ui, id))
}

/** The sheet ids of the worksheet tabs, in order. */
export function sheetTabIds(ui: Pick<RenderResult, 'getAllByRole'>): string[] {
  return ui.getAllByRole('tab').map(el => el.dataset.sheetId ?? '')
}

/** The active worksheet tab's sheet id. */
export function activeSheetTabId(ui: Pick<RenderResult, 'getByRole'>): string {
  return ui.getByRole('tab', { selected: true }).dataset.sheetId ?? ''
}
