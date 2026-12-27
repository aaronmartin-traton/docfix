# Word requirements documents, 3DEXPERIENCE and agent editing

Checked 2026-12-26. This is desk research: no Dassault product was run. Statements
marked *inference* are ours.

Dassault's own help site needs a login, so its documentation was read through a
[public mirror](https://help-3dexperience.aesvietnam.com/English/RmtUserMap/rmt-c-RequirementCapturefromMSWord.htm).
Check your own version.

## What each product depends on

### Requirement Capture for Word (Traceable Requirements Management)

- The add-in marks up selected text as chapters, requirements and comments. Its
  toolbar can show or hide "bookmarks for marked up and imported selections", and a
  checked-in file "retains all of the capture markers"
  ([About Requirement Capture](https://help-3dexperience.aesvietnam.com/English/RmtUserMap/rmt-c-RequirementCapturefromMSWord.htm)).
- Structure Capture reads Word's outline: heading text becomes chapters
  ([Structure Capture](https://help-3dexperience.aesvietnam.com/English/RmtUserMap/rmt-t-MSWord-StructureCapture-Use.htm)).
- The first line of the document should not be captured, and most selections that
  overlap imported ones are invalid
  ([Capture Rules](https://help-3dexperience.aesvietnam.com/English/RmtUserMap/rmt-c-RequirementCaptureRulesforMSWord.htm)).
- Content that starts with a hyperlink, image or OLE object is not imported
  ([Import](https://help-3dexperience.aesvietnam.com/English/RmtUserMap/rmt-t-MSWord-RequirementCapture-Import.htm)).

**Not public:** how markers are stored in the file, and what a re-import matches on.
*Inference:* losing a bookmark can break the link to an imported requirement.

### Reqtify

- It converts Word to a text file and finds requirements with regular expressions.
  Style names must match its configuration
  ([Technia](https://blog.technia.com/en/mbse/customising-the-word-type-in-reqtify), a reseller).
- Users report style names and table layout leaking into captured values
  ([Stack Overflow](https://stackoverflow.com/questions/74628923/reqtify-regex-issue)).
- Its Tagger finds requirements in a new version by their highlighted text. If that
  text changed, the user must reassign them by hand
  ([2020x overview, p. 24](https://www.dofware.com/files/CATIA-Reqtify-2020x-Product-Overview.pdf)).

*Inference:* do not let an agent change id text or paragraph styles.

### Collaboration for Microsoft

- On premises, an administrator can map platform attributes to Office file
  properties, and these synchronize at check-in and check-out
  ([Synchronizing](https://help-3dexperience.aesvietnam.com/English/MsfUserMap/msf-t-SyncProp.htm)).
- It "only recognizes documents created or checked out from the app itself"
  ([Saving](https://help-3dexperience.aesvietnam.com/English/MsfUserMap/msf-t-Save.htm)).

*Inference:* edit a copy, then bring the result back through the checked-out file.

### Tracked changes and bookmarks

IBM documents that, with Track Changes on, a moved bookmark stays at its old place
until the revision is accepted
([IBM](https://www.ibm.com/support/pages/bookmarks-disappear-when-moving-requirements-requisitepro-document)).
*Inference:* accept or reject changes before capture.

## How other tools edit `.docx`

| Tool | Licence | Writes by | Known limit |
|---|---|---|---|
| [python-docx](https://python-docx.readthedocs.io/) | MIT | Rewriting parsed parts | No API for [content controls](https://github.com/python-openxml/python-docx/issues/155), [bookmarks](https://github.com/python-openxml/python-docx/issues/109) or [tracked changes](https://github.com/python-openxml/python-docx/issues/340) |
| [docx4j](https://github.com/plutext/docx4j) | Apache-2.0 | Rewriting parts by default | Project notes warn untouched parts can change |
| [Open XML SDK](https://github.com/dotnet/Open-XML-SDK) | MIT | Rewriting parsed parts | Compatibility processing can [drop extension attributes](https://github.com/dotnet/Open-XML-SDK/issues/1519) |
| [Anthropic docx skill](https://github.com/anthropics/skills/blob/main/skills/docx/SKILL.md) | see repo | Editing raw XML | Merges runs and strips revision ids first |
| [docx-mcp](https://github.com/SecurityRonin/docx-mcp) | MIT | Rewriting changed parts | No lossless guarantee found |
| [SuperDoc](https://docs.superdoc.dev/editor/docx-support) | AGPL-3.0, with a proprietary engine | Copying untouched parts | Refuses edits in fields and content controls |
| [Aspose.Words](https://docs.aspose.com/words/python-net/product-overview/) | Commercial | Rewriting the document | [Loses digital signatures](https://docs.aspose.com/words/python-net/working-with-digital-signatures/) |

We found no local open tool that promises untouched content stays byte-identical.

## Facts the editor is built on

- `w14:paraId` must be unique in its part, above 0 and below 0x80000000
  ([MS-DOCX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/a0e7d2e2-2246-44c6-96e8-1cf009823615)).
  Microsoft does not promise that Word keeps it.
- The docx4j project measured Word keeping 17 of 17 ids on save, but 0 of 11 after one
  paragraph's id was removed
  ([CR-077](https://github.com/plutext/docx4j/blob/VERSION_17_3_10/docs/developer/change-requests/CR-077-a-paraid-on-every-paragraph-and-row-saved.md)).
  So new paragraphs get an id when the file uses them.
- Text in a data-bound content control is a copy. The value lives in a custom XML part
  ([python-docx #965](https://github.com/python-openxml/python-docx/issues/965)).
- A sensitivity label can be a separate part, `docMetadata/LabelInfo.xml`, as well as
  custom properties
  ([MS-OI29500](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/c0599e21-b77f-475e-99e0-bd647f60bcbb)).

## How the editor was checked

- 14 public documents and 2 of our own, edited in both modes: Microsoft's
  `OpenXmlValidator` (Microsoft 365 rules) reported no new errors in the edited files.
- LibreOffice "Accept All" matched direct mode, and "Reject All" matched the original
  for each kind of edit alone. One combination differs; see the
  [limits](../WORD-EDITING.md#limits).
- Not tested: Microsoft Word itself, 3DEXPERIENCE, Reqtify.
