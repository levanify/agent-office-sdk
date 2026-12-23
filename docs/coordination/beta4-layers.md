# Workbook protection, board layers and grouped records

Integration commit 99b03884ed6f4074292516986e274fe96f096353 passed 45 cases in 22 server suites with 1,887 assertions. Cleanup succeeded for each of the 11 independent test databases. The 1,104 distinct observations across installed SDK, HTTP and MCP matched the expected results, including overlapping grants, grouped records, PDF rotation and presentation-only visibility of board frames. Reuse of an observation by several requirements does not increase the observation count.

SH-70 ran 100 permitted edits on a protected workbook. The 95th percentile was 17.98 ms. This measures a single protected range workflow on that revision. The 50 ms threshold remains unchanged. For SH-65, both archived workbook hashes matched and the Excel-saved file reopened with the expected note at B3. No fresh Excel save was attempted. The earlier timing hold for notes and existing Office holds remain open.

Checks of 126 affected source and case bindings and 426 supporting records passed. These counts describe the affected roadmap and supporting records together. No feature changed its implementation stage through this evidence refresh. Follow-up integration must still confirm the dated presentation display, active schema revisions and later workstream changes.
