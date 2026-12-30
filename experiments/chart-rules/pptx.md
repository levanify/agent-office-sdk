# PPTX chart checks against ECMA-376 and Office

Test contract for H01, H06, H07, H08 and H14, supporting SL-32. This audit makes no new capability or release claim.

1. Start with synthetic charts created through the deck API. After an export, a title edit and another export, the chart must still open, refer to its workbook and report its original data.
2. Check axis references against both the XML type and the Office constraints. Respect the difference between an unsigned integer, the narrower Office range and a reference to an actual axis. Change a definition and its references together for a valid control. Break just the reference for a negative control.
3. Equivalent Boolean spellings on a label must have the same visible effect. A present element with a defaulted attribute is distinct from an absent element. Check explicit off and on cases too, so ignoring the setting cannot pass.
4. In the offline comparison, validate clean exports before generating mutations. Start each change from an unmodified seed. Identify it by chart family, location and operation. Each case must have a verdict from both the official schema and the SDK. A missing answer, lost case or failed process must fail the run.
5. Keep differences between schema acceptance and SDK diagnostics separate from drawing errors. Generic package checks can find broken references that a schema allows. A schema can reject markup outside the scope of those checks. Neither proves visual fidelity.

## Sources

- ECMA-376 fifth edition, Part 1 §§21.2.2.9, 21.2.2.31, 21.2.2.40, 21.2.2.121, 21.2.2.179, 21.2.2.188 and 21.2.2.189, and Annex A.5.1. Use the Part 4 Transitional schemas for these exports and Part 2 for package content types and relationships.
- MS-OI29500 (2026-05-19) §§2.1.1432 and 2.1.1446 restrict axis IDs to 2147483647 and require matching axes. §2.1.1504 concerns trendline labels. The number-format test uses a point label.

All examples are invented. Keep the standards, sample decks, fonts and generated output outside the contribution.
