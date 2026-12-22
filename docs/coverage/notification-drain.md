# WORK-H4 • V04 graceful notification shutdown

The server starts its database listener before returning an Office handle.
Closing a server while its notification subscription or first heartbeat is
in progress must release the listener, leave access checks conservative and
complete without reporting the host's deliberate disconnect as a failure.
When the server is running, keep reporting query failures, continue to
detect loss of the notification channel and restore revocation delivery.

Repeat early shutdown against isolated PostgreSQL. Check every report,
the final access state and remaining listener sessions. Exercise actual
Board and contact restarts as well as the existing interrupted listener
and access revocation case. The scope excludes application transaction
pools, save retries and distributed deployment qualification.

## Evidence for V04

The Board restart case passed but emitted a connection-closed error.
A temporary diagnostic confirmed that the rejected operation belonged
to the detached notification feed after shutdown. The driver's close
code was `ERR_POSTGRES_CONNECTION_CLOSED`. An immediate stop reproduced
the report in 2 of 15 runs, stopping just after HTTP startup in 4 of 15
runs and waiting for the first heartbeat in 0 of 15 runs. The driver
stack showed the forced pool close in `AccessNews`. No save failure
was observed.

The [first failure](evidence/work-h4-46f5e237-notification-red.json)
at `46f5e237` captured nine reports across 32 early shutdowns. At
`29948cdb` the same case observed no reports and no remaining news
sessions. The listener accepts that specific cancellation only after
the host closes and the feed has been detached. A running server still
reports genuine connection failures.

Eight cases passed in five suites with isolated PostgreSQL. Both the
Board and contact restart cases ran without the diagnostic. The
interrupted notification and two-server cases still reported live
connection losses, restored access checks and enforced revocations.

At `94ab162b`, checking the current feed after the asynchronous call
also passed the strict server types and all lint and formatting checks.
The same eight cases passed again with 85 assertions. The structural
audit reported 1,492 entries, all still on hold, with zero errors.
The combined and release checks remain separate.
