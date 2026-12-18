export const plainMessage = (message: string): string => message.replace(/(?<!\s)\s*(?:Add|Say|Send) "\w+": true[^.]*\.?/g, '').replace(/ with [a-z]{3,}(?:[A-Z][a-z]+)+(?=[.,;]|$)/g, '').trim()
