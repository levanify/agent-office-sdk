# ACTION-UNDO

[Registered lifecycle action](../../../coverage/specifications.json) · [WORK-K1](WORK-K1.md) · [T21, T23, E08](../../../capabilities.md)

## Purpose and interface

A person editing inside an MCP chat can undo the latest saved change. If Office commits but the host loses its reply, the next press of Undo must recover that operation. The request carries one target change, its generation-scoped change ID and the request and seen tokens from the original view. The host receives a result, a refusal, a review link or an explicit unknown outcome.

## Safety and acceptance

Use the current host connection and the normal authorized undo action. Never manufacture a success after a timeout. An intervening refresh must leave the original retry payload intact. No parallel submissions for one click. A new target needs its own operation. Clear completed or definitively refused attempts. Limit pending state to this open file session. Keep server history and approval rules unchanged.

In the embedded browser, save a cell and drop the first successful undo response. Verify that the server restored the cell. Press Undo again after a refresh. Require identical arguments, one history entry and a cleared undo affordance. Check normal successive undos and refusal behavior separately. Closing the session discards transient retry state. Server-side idempotency remains durable.

## Compatibility and dependencies

Reuse existing MCP action definitions, FileCalls and the host view. Keep ordinary round trips and timeout budgets unchanged. No new public API, database type or migration. Check parity against a repeated HTTP and MCP undo on a real file. Desktop Office and SDK lifecycle coverage are tracked separately.
