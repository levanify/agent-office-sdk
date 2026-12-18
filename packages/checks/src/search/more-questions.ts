import type { Question } from './finance-questions.ts'

type Kind = 'model' | 'deck' | 'report'
const asks = (words: string, name: string, kind: Kind, text: string): Question => ({ asks: words, finds: [[name, kind, text]] })

export const moreQuestions: readonly Question[] = [
  asks('Kestrel gross profit', 'Kestrel Foods', 'model', 'Gross profit'), asks('kestrl foods factory utilization', 'Kestrel Foods', 'model', 'Factory utilisation'),
  asks('Kestrel head count', 'Kestrel Foods', 'model', 'Headcount'), asks('johor factory', 'Kestrel Foods', 'deck', 'Johor'),
  asks('packaging supplier settlement', 'Kestrel Foods', 'report', 'packaging'), asks('how much of sales do the supermarkets make', 'Kestrel Foods', 'report', 'supermarket'),
  asks('Halden software gross margins', 'Halden Software', 'model', 'Gross margin'), asks('halden lifetime value of a customer', 'Halden Software', 'model', 'Lifetime value'),
  asks('Halden option dilution', 'Halden Software', 'model', 'Share options'), asks('servers in the basement', 'Halden Software', 'report', 'basement'),
  asks('former employees who claim ownership', 'Halden Software', 'report', 'former employees'), asks('german rivals', 'Halden Software', 'deck', 'Germany'),
  asks('Marrow rent cost', 'Marrow Health', 'model', 'Rent'), asks('marrow covenant head room', 'Marrow Health', 'model', 'Covenant headroom'),
  asks('clinics in Penang', 'Marrow Health', 'deck', 'Penang'), asks('insurers pay late', 'Marrow Health', 'report', 'Insurers pay'),
  asks('Tidewater container volumes', 'Tidewater Ports', 'model', 'Container'), asks('tidewater payback', 'Tidewater Ports', 'model', 'Payback period'),
  asks('tidewater dividend yields', 'Tidewater Ports', 'model', 'Dividend yield'), asks('flooded warehouses', 'Tidewater Ports', 'report', 'flood'),
  asks('oil leak north quay', 'Tidewater Ports', 'report', 'north quay'), asks('610 million bonds', 'Tidewater Ports', 'deck', '610'),
  asks('Orchid ecommerce revenue', 'Orchid Retail', 'model', 'Online revenue'), asks('orchid new store openings', 'Orchid Retail', 'model', 'Store openings'),
  asks('silk scarves', 'Orchid Retail', 'deck', 'silk'), asks('loss making shops', 'Orchid Retail', 'deck', 'loss-making'),
  asks('Lumen allowed returns', 'Lumen Grid', 'model', 'Allowed return'), asks('lumen maturities', 'Lumen Grid', 'model', 'Maturity profile'),
  asks('power cuts after storms', 'Lumen Grid', 'report', 'Storms'), asks('rating A minus', 'Lumen Grid', 'deck', 'A minus'),
  asks('Basalt co2 price', 'Basalt Cement', 'model', 'Carbon price'), asks('basalt coal price sensitivity', 'Basalt Cement', 'model', 'coal price'),
  asks('fatal accidents', 'Basalt Cement', 'report', 'accidents'), asks('kiln fuel savings', 'Basalt Cement', 'deck', 'kiln'),
  asks('Finch catastrophe loss', 'Finch Insurance', 'model', 'Catastrophe losses'), asks('finch excess capital', 'Finch Insurance', 'model', 'Excess capital'),
  asks('flood reinsurance Bermuda', 'Finch Insurance', 'report', 'Bermuda'), asks('car repair costs', 'Finch Insurance', 'deck', 'Repair costs'),
  asks('Sable leased trucks', 'Sable Logistics', 'model', 'Trucks leased'), asks('sable downside', 'Sable Logistics', 'model', 'Downside case'),
  asks('furniture maker contract tender', 'Sable Logistics', 'report', 'furniture'), asks('warehouse fire', 'Sable Logistics', 'report', 'fire'),
  asks('depots', 'Sable Logistics', 'deck', 'depots'), asks('Juniper occupancy rate', 'Juniper Hotels', 'model', 'Occupancy'),
  asks('juniper F&B', 'Juniper Hotels', 'model', 'Food and beverage'), asks('bridge loan repayment', 'Juniper Hotels', 'deck', 'bridge loan'),
  asks('chinese guests', 'Juniper Hotels', 'deck', 'China'), asks('water shortage', 'Juniper Hotels', 'report', 'Wells'),
  asks('beach ownership', 'Juniper Hotels', 'report', 'beach'), asks('phuket renovation', 'Juniper Hotels', 'deck', 'Phuket'),
]
