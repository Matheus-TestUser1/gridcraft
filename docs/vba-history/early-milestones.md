# Early development milestones — reconstructed record

The original development was local. This short chronology restores the surviving
technical milestone assignments from earlier development records; it is not a claim
that independent GitHub releases or per-version source trees exist for each number.
No historical test count is inferred.

| Milestone | Recovered technical scope | Supporting retained contract |
| --- | --- | --- |
| v1–v2 | External interpreter/host prototype, basic procedures/variables/control flow, Sheets/Range/Cells and text UserForms with Initialize/Click/Change. The individual v1/v2 boundary is not preserved. | [Runtime](../vba-runtime.md), [binary-form predecessor context](../vba-binary-forms.md) |
| v3 | First bounded binary MS-OFORMS discovery from vbaProject.bin and a six-control subset; existing streams retained. Modal scheduling and persistent module state followed later. | [Binary forms](../vba-binary-forms.md) |
| v4 | Typed module/Static state between events, modal/nested Show and QueryClose/cancellation, expanded text-control properties and basic range formatting/clearing. | [State/modal contract](../vba-runtime-state.md), [runtime](../vba-runtime.md) |
| v9 | Project Explorer, properties, source/form/output regions and draft/conflict guards in the first workbench iterations. | [Editor contract](../vba-editor.md) |
| v10 | Compact original-icon toolbar, maximized/restorable editor and return-to-sheet workflow. | [Editor contract](../vba-editor.md) |

The linked contracts were updated by later milestones. Their current preambles do
not turn a historical capability/checkpoint number into a current setup instruction.
Use [the current README](../../README.md) to build and run the paired v63 source.
