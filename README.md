# smile_auto

## v0.9.15.1 — twinBASIC compile hotfix

The hotfix renames the form-level PO ID array from `mId` to `mPOIds` to avoid ambiguity with the BASIC `Mid` statement. This is a source-level fix; Windows compilation remains to be verified. All SQL operations remain read-only.

To apply to an existing extracted v0.9.15 source tree:

```powershell
py -3 hotfixes/v0.9.15.1.py "C:\path\to\SmileBO_Recovery_v0.9.15"
```

Reimport `VB6_Automation_Preview/SmileBO_Automation_Preview.vbp` into twinBASIC Win32, or apply the same identifier rename to the existing imported project.

Only the incremental hotfix is currently stored here. The full project has not been published because this repository is public. Before uploading the full active source, change repository visibility to Private and ensure you have rights to store the recovered code. Never commit SQL exports, credentials, real PO documents or original vendor binaries.
