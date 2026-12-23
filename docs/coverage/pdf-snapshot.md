# PD-01 · PDF page-count snapshot

An authorized reader receives a small internal snapshot identifying the page count. Only page addresses in that range may anchor a selection. Keep the existing byte representation, the compact ASCII JSON object with one pages field containing an integer from 1 to 10000. The snapshot must contain no original page text, filenames, tokens or source bytes.

Saving and reopening an intact snapshot must reproduce the count, address bounds and bytes in any engine without browser or server globals. Fail the internal open operation on duplicate fields, extra data, noncanonical counts or malformed bytes. Reject oversized input before conversion. The public upload and page request boundaries retain their typed refusal behavior. Snapshot handling cannot change access rights, the original download, history or retry behavior.
