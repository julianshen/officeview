import { fireEvent, type RenderResult } from '@testing-library/react'

export type AddressSpaceOption = 'Displayed cell' | 'Original cell'

/** The radio option for an address space value. */
export const addressSpaceOption = (space: 'display' | 'source'): AddressSpaceOption => space === 'source' ? 'Original cell' : 'Displayed cell'

/**
 * Opens "More sheet actions" and picks the address space radio (`screen` or a render result).
 * Synchronous, and it throws synchronously, so a missing control fails the calling test rather than becoming an
 * unhandled rejection. Never call it inside `act`: the menu opens on the click's render, which `act` defers.
 */
export function chooseAddressSpace(ui: Pick<RenderResult, 'getByRole'>, option: AddressSpaceOption): Promise<void> {
  fireEvent.click(ui.getByRole('button', { name: 'More sheet actions' }))
  fireEvent.click(ui.getByRole('menuitemradio', { name: option }))
  return Promise.resolve()
}
