# @office/office-addins

**The Office add-ins are in preview.** Preview means you can use it now, but it may change without our compatibility promise. Do not keep important files in it yet.

Known limits: they run only as a local development pane, and installing the package does not add them to Office.

Call `openExcel` or `openPowerPoint` from the corresponding Office host and handle a refusal before using the pane or companion. The public exports include runtime interfaces for testing host behavior, source mappings and chart definitions.

The SDK archive contains the host adapters. Installing it does not register an add-in with Office. Native Office verification requires the task pane and a supported host.
