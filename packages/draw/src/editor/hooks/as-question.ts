export const asQuestion = (box: HTMLDialogElement): (() => void) => { box.showModal(); box.focus(); return () => { box.close() } }
