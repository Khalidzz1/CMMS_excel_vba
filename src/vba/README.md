# VBA source layout

- `modules/`: eight operational standard modules plus `ThisWorkbook.cls` host-event code.
- `legacy/`: a second PDF-report implementation extracted from the file but not called by the current DI workflow; it is retained only for review.
- `host-objects/`: 18 worksheet class modules. The inspected versions contain only the default declarations and no worksheet event procedures.

## Import notes

1. Work on a **copy** of the original `.xlsm` workbook, never on a production copy.
2. Import the `.bas` modules from `modules/` through the VBA editor (`Alt+F11` → File → Import File).
3. `ThisWorkbook.cls` is host-object code: copy its event procedures into the workbook's `ThisWorkbook` code pane; do not import it as an ordinary standard module.
4. The `Sheet*.cls` files are provided for traceability only and do not contain custom logic in the inspected version.
5. Do **not** import the archived `legacy/Module_RapportDI_legacy_review_only.bas` into a live workbook without correcting its sheet names, header rows and field mapping.
6. In `modUtil.bas`, `MDP_PROTECTION` is intentionally replaced with `CHANGE_ME_BEFORE_USE`. Set a new local value only after redesigning the protection/security model. This placeholder is not a secure credential.

The exported source was statically extracted from the embedded VBA project. It has not been compiled or executed in desktop Excel as part of this review.
