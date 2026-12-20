import type { Lifetime } from '@office/draw/editor'
import type { AgentControls } from '../../model/activity.ts'

export function agentPanel(life: Lifetime, parent: HTMLElement, agent: AgentControls) {
  const panel = document.createElement('details'), heading = document.createElement('summary')
  const list = document.createElement('ol'), revoke = document.createElement('button'), status = document.createElement('p')
  heading.textContent = 'Agent activity'
  revoke.textContent = 'Revoke approvals'
  status.setAttribute('aria-live', 'polite')
  const draw = () => {
    const entries = agent.activity(), last = entries.at(-1)
    revoke.disabled = !last || last.outcome === 'revoked'
    status.textContent = !last ? 'No agent activity in this pane.' : last.outcome === 'revoked' ? 'Approvals revoked.' : 'Recent activity in this pane.'
    list.replaceChildren(...entries.map(({ operation, outcome }) => {
      const line = document.createElement('li')
      line.textContent = operation + ' · ' + outcome
      return line
    }))
  }
  panel.append(heading, status, revoke, list)
  parent.append(panel)
  life.listen<HTMLElementEventMap, 'click'>(revoke, 'click', agent.revokeAll)
  life.follow(agent.subscribe, draw)
  life.until(agent.revokeAll)
  draw()
}
