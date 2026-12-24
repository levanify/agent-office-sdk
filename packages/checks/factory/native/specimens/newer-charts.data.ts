export const spokes = {
  labels: ['Speed', 'Price', 'Style', 'Range', 'Comfort'],
  series: [
    { name: 'Car A', values: [4, 3, 5, 2, 4] },
    { name: 'Car B', values: [3, 5, 2, 4, 3] },
  ],
}
const high = { name: 'High', values: [16, 15, 13, 17, 18] },
  low = { name: 'Low', values: [9, 8, 7, 11, 13] },
  close = { name: 'Close', values: [14, 9, 12, 16, 14] }
const days = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri']
export const week = { labels: days, series: [{ name: 'Open', values: [10, 14, 9, 12, 15] }, high, low, close] }
export const ranges = { labels: days, series: [high, low, close] }
export const score = {
  labels: ['Now', 'Least', 'Fair', 'Good', 'Most'],
  series: [{ name: 'Score', values: [70, 0, 50, 80, 100] }],
}
export const visits = {
  labels: ['Visits', 'Baskets', 'Orders', 'Returns'],
  series: [{ name: 'People', values: [900, 420, 180, 25] }],
}
export const shop = {
  labels: ['Shoes', 'Hats', 'Phones', 'Laptops'],
  outerLabels: [['Clothes', 'Clothes', 'Tech', 'Tech']],
  series: [{ name: 'Sales', values: [30, 10, 20, 40] }],
}
