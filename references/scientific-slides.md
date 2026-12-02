# Scientific narrative and review rules

## Claim-first page planning

Start with the work order's audience and decision context. Extract the research question, method, principal results, limitations, and conclusion as separate evidence units. A page is justified by a communicative role, not by the availability of a source paragraph. Typical roles are context, question, approach, result, comparison, limitation, synthesis, and outlook; use only roles supported by the material and requested time.

For a short talk, keep background to the minimum needed to interpret the results. Give each principal result its own page when the slide count permits. A methods page should explain the design logic and conditions needed to interpret the result, not reproduce the full experimental section. A closing page should state the supported answer to the research question and named limitations, not introduce new evidence.

Every slide title should convey a defensible page claim or a required structural label. Use body text for evidence and conditions, not for a second abstract. Retain qualifiers such as dataset, baseline, temperature, sample size, significance, and scope. Separate authors' conclusions from the presenter's inference in notes and evidence records.

## Evidence mapping

A source locator is actionable only if another person can find the same evidence without guessing. Preferred forms are:

- `PDF p. 5, §3.2, paragraph beginning ...`;
- `PDF p. 7, Fig. 4b and caption, treatment = ...`;
- `Table 2, rows ..., columns ..., unit ...`;
- `starting-deck.pptx, slide 6, shape "Chart 3"`.

Bind each numeric statement to the same source location as its unit and conditions. Preserve negative and null findings. Do not merge results from distinct populations, conditions, or figures into one statement unless the source makes that synthesis. If a page contains several claims, identify which source supports each.

For direct quotations, retain wording and quotation marks in notes or evidence files. For paraphrases, retain scientific scope rather than sentence form. If sources conflict, report the conflict and avoid choosing silently.

## Visual integrity

Original vector/raster figures are evidence, not decoration. Retain axis labels, legends, scale bars, uncertainty encoding, panel identifiers, and captions needed for interpretation. Do not crop away contradictory panels or conditions to strengthen a narrative. A cropped panel must still be identified by original figure and panel number.

Replot only from explicit numerical data. Record extraction method, exact value mapping, transformations, units, and uncertainty. Do not digitize values visually when the task forbids it or the figure resolution does not support the claimed accuracy. Native charts are preferred for editability, but they must not imply higher precision than the source.

If a requested visual is unavailable, use a source-supported table or concise text and log the missing visual. Never generate an illustrative scientific result without a prominent synthetic/example designation; formal case results must never be synthetic.

## Template and local editing

Inspect slide size, masters, layouts, placeholders, theme fonts, and existing objects before construction. Fill actual placeholders where possible. A template is not honored by merely copying its background color. Added text boxes must use compatible margins, type hierarchy, and theme colors and must not cover footers or protected logos.

For local edits, distinguish content changes from side effects. Only the requested slides/objects should differ. Record shape names or ids in change records and compare the before/after deck structurally. Reordering, deleting, and replacing layout are separate operations and need explicit justification.

## Visual and scientific QA

Review every rendered slide at a readable scale. Look for clipped text, overflow, wrapped titles, tiny citations, empty placeholders, stretched images, obscured legends, misaligned tables, inconsistent footers, and missing fonts. Structural bounds checks do not prove that rendering is correct; inspect the real previews.

Then perform a source-to-slide pass independent of the builder: compare every number, unit, comparison direction, figure number, and citation against the source. Finally perform a slide-to-source pass to catch unsupported additions. Record both the defect and its resolution in `change_records.json`.

A technically valid file does not establish scientific correctness. A valid narrative with no native/rendered artifact is also incomplete. Final status must reflect both dimensions.
