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
