# ACTION-UNDO

[Registered lifecycle action](../../../coverage/specifications.json) · [WORK-K1](WORK-K1.md) · [T21, T23, E08](../../../capabilities.md)

## Purpose and interface

A person editing inside an MCP chat can undo the latest saved change. If Office commits but the host loses its reply, the next press of Undo must recover that operation. The request carries one target change, its generation-scoped change ID and the request and seen tokens from the original view. The host receives a result, a refusal, a review link or an explicit unknown outcome.

## Safety and acceptance

Use the current host connection and the normal authorized undo action. Never manufacture a success after a timeout. An intervening refresh must leave the original retry payload intact. No parallel submissions for one click. A new target needs its own operation. Clear completed or definitively refused attempts. Limit pending state to this open file session. Keep server history and approval rules unchanged.

In the embedded browser, save a cell and drop the first successful undo response. Verify that the server restored the cell. Press Undo again after a refresh. Require identical arguments, one history entry and a cleared undo affordance. Check normal successive undos and refusal behavior separately. Closing the session discards transient retry state. Server-side idempotency remains durable.

## Compatibility and dependencies

Reuse existing MCP action definitions, FileCalls and the host view. Keep ordinary round trips and timeout budgets unchanged. No new public API, database type or migration. Check parity against a repeated HTTP and MCP undo on a real file. Desktop Office and SDK lifecycle coverage are tracked separately.

## Leaving while an SDK undo awaits approval

After an authorized undo returns waiting_for_approval, the browser exposes its existing approval question and the public Office.takeBack promise remains pending. If the person explicitly signs out or someone else signs in before answering, settle the initiating promise as left. This result means the person left the question. It neither declines nor approves anything on the server. Clear the local question with the caller scope. A delayed UI callback must not publish a success notice or affect the next caller. The current person can still finish a separate undo.

Drive the joined Office and Connection with validated undo and sign-out replies, pending host decisions, and a deterministic clock. Verify that sign-out causes no decision or replay, no stale success and no remaining question. Verify ordinary approval, leave and review results separately. Retain server authorization, approval policy, history, retry identities and public result shapes. Reuse [WORK-K1](WORK-K1.md) waiting semantics without additional network traffic or durable state. No inference about the outcome of an already sent decision.
