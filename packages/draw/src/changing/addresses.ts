const opens = /^(https?:\/\/|mailto:|tel:)\S+$/i
export const mayOpen = (address: string): boolean => opens.test(address)
