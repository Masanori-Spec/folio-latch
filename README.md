# FolioLatch 1.0

[配布ZIPをダウンロード](./FolioLatch-v1.0.zip)。GitHubの「Code → Download ZIP」ではなく、この配布ZIPを使ってください。


**Restart page numbering in selected DOCX sections without silently shifting
the unselected sections' page labels.**

When a later section is configured to continue numbering from the previous
section, changing only an earlier start propagates the new numbers. For a
printed manual, form binder or amended report with an already distributed
page index, this can invalidate later page references.

FolioLatch is a free local CLI for a conservative section-numbering model.
Give it the independently observed PAGE numbers in each source section and
the desired start for each selected section. It calculates the naïve shift,
checks the observation against the XML model, and inserts downstream
explicit-start guards only where needed to keep the original labels in
every unselected section. It does not modify original documents.

## Quick start

Python 3.10+, lxml 5–6 (free local package; requirements.txt lists it).
No service or account needed. Extract and run:

```sh
python folio_latch.py inspect examples/jobs/source.docx review
python folio_latch.py apply examples/jobs/source.docx examples/jobs/plan.json repaired
```

Use new output directory names. The first command writes receipt.json
and plan-template.json. The second writes receipt.json and patched.docx
with decision conditional_on_observed_pagination. Exit 0 means successfully
prepared, not automatically verified actual layout. Exit 2 means invalid,
unsupported or inconsistent input or I/O error. Require exit 0 and a complete
receipt/file before using output. On interruption a partial directory
may remain.

Open the bundled source.docx, naive.docx and guard/patched.docx in Word or
Writer print preview with fields updated. The WML source is a fictional
manual with a plain dynamic PAGE footer marked FOLIO.

## Example

| Section | Observed source | Naïve restart sec 2 | FolioLatch |
|---|---|---|---|
| 1 | 1, 2 | 1, 2 | 1, 2 |
| 2 (selected) | 3, 4 | 13, 14 | 13, 14 |
| 3 | 5 | 15 | 5 |
| 4 | 22, 23 | 22, 23 | 22, 23 |

Section 3 originally continued from section 2. FolioLatch explicitly sets
its start to 5. Section 4 already has a restart, which is unchanged.
All three numbering sequences were confirmed in actual Writer PDF renderings.
The no-op example preserves the input DOCX bytes exactly.

## Your document

1. Start with a trusted, unsigned, macro-free, standard Transitional DOCX
   using next-page section breaks and ordinary decimal PAGE numbering.
   Save a backup as usual. Inspect the file. The section ordinals are 1-based
   in document order; body_child_range identifies the direct paragraph/table
   child range (including the section-break paragraph), **not physical pages**.
2. Open the unchanged source in your word processor, update PAGE fields and
   inspect the actual print layout (show section breaks as needed). Identify
   every physical page assigned to each section and record its visible
   integer PAGE label in order. If a blank page intervenes, a page lacks a
   label, labels are produced by nonstandard field expressions, or a section
   boundary cannot be identified, this workflow is not applicable.
3. Copy plan-template.json. Retain version, source_sha256 and section ordinals.
   Fill each observed_page_numbers list. Select desired section starts in
   changes (1-based section numbers). Example:
   
```json
{
  "version":1,
  "source_sha256":"COPY EXACT SOURCE SHA FROM TEMPLATE",
  "sections":[
    {"section":1,"observed_page_numbers":[1,2]},
    {"section":2,"observed_page_numbers":[3,4]},
    {"section":3,"observed_page_numbers":[5]},
    {"section":4,"observed_page_numbers":[22,23]}
  ],
  "changes":[{"section":2,"start":13}]
}
```

4. Apply to the same source DOCX and edited plan. The hash must match.
   The complete observed list for every section must match the supported
   model: explicit section start, otherwise previous section's last page + 1
   (first implicit start 1). Check receipt.json for observed/naive/planned
   sequences and the reasons selected_restart/downstream_guard/unchanged.
5. Open patched.docx in the intended application, update fields, and verify
   actual physical page counts, section boundaries, page labels and layout
   for the whole document before using/distributing it. If edited or layout
   changes, create a new observation and plan. The app does not render or
   automatically infer pagination from XML. It does not update cached fields,
   cross-references or tables of contents.

## Gate

Only positive decimal starts/labels 1..99,999 supported. New section start
parity must match its original observed start. This is a conservative
restriction for page-side and layout concerns, not proof of unchanged
layout. When a section lacks a start attribute and its new continuation
already equals the desired start, retain that implicit behavior; otherwise
add an explicit start. Existing explicit starts are retained when correct,
or set to the desired value. We never clear an existing restart. The
unselected sections' original observed sequences are checked with the
same physical page counts. Repeated page numbers across sections may be
intentional: this is not a unique-page-label allocator.

Only word/document.xml may change; inside it, new/updated w:pgNumType/@w:start
values are installed in schema child order, preserving existing format and
checking all other XML structurally. Other ZIP part payloads are verified
byte-identical. The changed XML may be reserialized; ZIP headers/compression
are not guaranteed identical. When no start attribute changes, copy the
original DOCX bit-for-bit.

## Primary sources and distinction

- [ECMA-376 Part 1 §17.6.12](https://ecma-international.org/publications-and-standards/standards/ecma-376/)
  defines section page numbering. [Published 1st-edition OOXML text mirror](https://c-rex.net/samples/ooxml/e1/Part4/OOXML_P4_DOCX_pgNumType_topic_ID0EYWCT.html)
  describes continuation when the start attribute is omitted.
- [Microsoft Open XML PageNumberType](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.pagenumbertype)
  documents w:pgNumType and the section start. [Microsoft Word section page
  number instructions](https://support.microsoft.com/en-gb/word/customize-page-numbers-and-their-formats-in-different-word-document-sections)
  show individual start settings. [Microsoft section breaks](https://support.microsoft.com/en-us/word/use-section-breaks-to-change-the-layout-or-formatting-in-one-section-of-your-word-document)
  explains the next/continuous/even/odd page distinctions.
- [LibreOffice Writer Page Numbers](https://help.libreoffice.org/latest/en-US/text/swriter/guide/pagenumbers.html)
  documents the page field and page-style/page-number changes.

Word and Writer already offer numbering changes. This tool provides the
specific offline guard plan and the complete before/naive/guarded label
receipt tied to observed pagination and source hash, instead of requiring
manual calculations and downstream edits. NumLatch handles numbered
paragraph lists; HeaderFence handles header/footer part sharing;
FolioMatch handles PDF page labels. This is a different constrained
Word section PAGE numbering workflow, not new document semantics or patentability.

## Supported profile and limits

- Standard Transitional .docx, conventional main/document/settings parts,
  direct paragraphs/tables and next-page sections. At most 100 sections,
  500 observed pages/section, 5,000 total pages, 64 MiB ZIP, 128 MiB expanded,
  2,048 parts. Positive decimal page labels; no chapter prefixes, nondecimal
  formats, continuous/odd/even section breaks, first-page/odd-even header
  switching, active mirrored/bookfold settings, tracked main-body content, active revision tracking/protection or signed
  packages, macros, embedded objects/ActiveX, alternate chunks or content
  controls/unsupported section props in the main body.
- Existing ordinary default PAGE field formatting/layout is assumed from the
  user's observations. We do not validate every possible field code,
  template, header/footer content, page border, footnote, image, linked
  resource, markup or Word rendering semantic. No untrusted-file
  protection, layout engine, full OOXML validator, removal of active
  content, or automatic original-output typography comparison.
- This is conditional on the supplied true physical pagination and label
  observations remaining valid. Changing digits can reflow text and fields;
  numbering parity alone is not layout certification. Verify in your own
  application. Microsoft Word itself, arbitrary production files,
  other devices/versions, demand and time savings are untested.
- Retain the original; reports include offsets/counts but no source paragraph
  text. The copied DOCX still contains all original contents; keep private.

## Verify

```sh
python tests/verify.py
python tests/native_writer.py
python tests/native_sample.py
```

The independent test uses nearest-restart arithmetic, brute-force
enumeration of minimal changed-attribute counts, stdlib XML/ZIP comparison
and the actual CLI. The native test requires installed LibreOffice Writer
and Poppler pdftotext and renders controlled synthetic before/naive/guarded
documents, plus saves/reopens selected patched DOCX. See verification/.
MIT License.
