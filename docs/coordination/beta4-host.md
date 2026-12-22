# Combined client checks at 90f066c7

The integration revision is 90f066c7dd97d7f7fe09b91c8ec5bc502806a853. This was a focused run on that revision. The 38 service cases exercised installed SDK, HTTP and MCP clients, including 822 matched observations. The 13 Chromium cases exercised the editors. Two timing cases captured samples. Together the 53 cases made 1,853 assertions. The Excel note file replay matched both digests at B3.

SH-70 protected input took 24.49 ms at the 95th percentile. SH-65 note acknowledgement took 57.84 ms against the 50 ms budget. Keep SH-65 open. The prior 41.02 ms measurement belongs to c727358c. Older Word and timing comparisons for DO-16 remain on disk and need a new run on the combined product. No native Office or release qualification is implied.

The SH-70 selection assertions originally failed at c001acf1 with A1 instead of B3 and B1 instead of C1. The private first-run JUnit record confirms both assertions. The later 59b30ed4 run repeated both after changing a separate pointer case in the same module. Keep both reports on disk. Bind the original first failures and require separate review of the exact module revision before accepting this evidence. The remaining 128 selected claims passed the focused history check with 420 receipts.
