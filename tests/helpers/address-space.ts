import { fireEvent, type RenderResult } from '@testing-library/react'

export type AddressSpaceOption = 'Displayed cell' | 'Original cell'

/** The radio option for an address space value. */
export const addressSpaceOption = (space: 'display' | 'source'): AddressSpaceOption => space === 'source' ? 'Original cell' : 'Displayed cell'

/** Opens "More sheet actions" and picks the address space radio (`screen` or a render result). The clicks are synchronous, so callers inside `act` keep their timing. */
export async function chooseAddressSpace(ui: Pick<RenderResult, 'getByRole'>, option: AddressSpaceOption): Promise<void> {
  fireEvent.click(ui.getByRole('button', { name: 'More sheet actions' }))
  fireEvent.click(ui.getByRole('menuitemradio', { name: option }))
}
