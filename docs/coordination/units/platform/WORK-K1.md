# WORK-K1

[Registered specification](../../../coverage/specifications.json) · [Original cases](../../../capabilities.md) U08, T21

Bound the lifetime of typed remote calls and their retries.

## User and agent contract

Given an action, validated result schema, host connection and lifetime, keep one serialized request and change ID during ambiguous retries. Return a typed result or explicit failure.

## Acceptance and refusal

Closing during backoff must settle the pending promise and cancel the timer. A closed client cannot send another action. An open client can retry without changing the ID. Sign-out must prevent replay across identities.

## Authority, persistence and compatibility

The host session owns the transport. Do not persist tokens or retry state. Never imply an in-flight write was rolled back. Keep the existing retry count, delays, older-server negotiation and public types. Remove disposal callbacks when a wait ends. No new database, product engine or wire schema. The broader [K1 lifecycle](../../../coverage/expanded-plan.md#k1--typed-operations-and-lifecycle) and package consumer checks remain separate.
