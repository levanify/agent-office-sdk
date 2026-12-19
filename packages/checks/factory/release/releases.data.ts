export const releases = {
  app: { title: 'People try our hosted app', upTo: '5.3' },
  chat: { title: 'It works inside Claude and other chat apps', upTo: '5.5' },
  customers: { title: 'Customers build on our service or run it themselves', upTo: '5.6' },
} as const satisfies Readonly<Record<string, { readonly title: string; readonly upTo: string }>>
