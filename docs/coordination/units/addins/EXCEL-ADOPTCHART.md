# EXCEL-ADOPTCHART · excel.adoptChart

[Registered operation](../../../coverage/specifications.json#L670) under XL05. See [Appendix G](../../../coverage/expanded-plan.md#L2245).

A person reviews an existing native Excel chart and approves excel.adoptChart. Record only its reviewed, plain visible title and stable identity in this workbook. Leave the native object intact.

## Observable result

Resolve worksheet, chart name and stable chart ID using ExcelApi 1.7 or newer. Verify the prior version and title again on reopen. Only apply to the adopted chart. Conflicting user edits, reused names, read-only files, expired permission and uncertain format inspection prevent writes. Check native readback before advancing ownership. Guard undo and redo by identity, title and revision. Identical retries within one approval share the result.

## Boundaries

The trusted host provider must attest to the current chart and support for plain title edits. Never accept extension safety from command input or a workbook setting. Require one approved workbook and chart, active editor, known registered kind and visible title of 1 to 255 characters. Keep one versioned setting per adopted identity. No source cells or credentials are stored. Use a bounded number of sync calls independent of chart data size. Report uncertain writes for inspection because the host lacks multi-call atomicity. Main coordinates installed host retention and OOXML inspection. Platform owns authenticated grants and durable replay.
