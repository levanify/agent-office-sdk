export const travels = [
  'access_change', 'artifact', 'change', 'draft', 'draft_file', 'folder', 'folder_change', 'given_copy', 'grant', 'link', 'member', 'request', 'review_item', 'search_entry', 'session', 'snapshot', 'source_file', 'source_use', 'team', 'team_member', 'workspace',
] as const
export const staysBehind = [
  'action_use', 'agent_work', 'app_version', 'approval', 'arrival', 'export', 'invite', 'job', 'look', 'move_in', 'move_out', 'plan', 'search_word', 'sent', 'signed_once', 'signing_key', 'taken_away', 'upload',
] as const
export type Travels = (typeof travels)[number]
export const changedOnTheWay: Readonly<Partial<Record<Travels, string>>> = {
  artifact: "jsonb_build_object('server', null, 'server_until', null)",
  session: "jsonb_build_object('key_print', 'moved ' || t.id, 'refresh_print', null, 'old_refresh_print', null, 'client_id', null, 'signed_with', null, 'ended_at', coalesce(t.ended_at, now()))",
}
