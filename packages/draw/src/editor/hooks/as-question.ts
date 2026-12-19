export const asQuestion = (afterwards: () => void) => (box: HTMLDialogElement): (() => void) => {
  box.showModal()
  const field = box.querySelector<HTMLInputElement | HTMLTextAreaElement>('input:not([type="checkbox"], [type="radio"]), textarea')
  if (field === null) box.focus(); else { field.focus(); field.select() }
  return () => { box.close(); afterwards() }
}
