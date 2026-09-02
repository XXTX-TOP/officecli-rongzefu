# Rongzefu Office file policy

All Rongzefu Word, Excel, and PowerPoint work should go through the local
OfficeCLI toolchain.

## Default behavior

- Use OfficeCLI first for `.docx`, `.xlsx`, and `.pptx` inspection, validation,
  conversion, and QA.
- If a non-OfficeCLI fallback is needed, record why it was needed and turn the
  recurring gap into an OfficeCLI improvement.
- Log QA passes with `scripts/rzf-office-qa` so repeated issues can be promoted
  into source fixes or project generators.
- Treat known Chinese formal-letter patterns as project style warnings unless
  they create a real delivery risk.
- Summarize accumulated issues with `scripts/rzf-summarize-issues`, including
  actionability, fix-layer ownership, repeated file checks, and repeated issue
  patterns.
- Read `Automated Improvement Plan` after each summary run so logged writing
  issues become prioritized QA, OfficeCLI-source, Rongzefu-generator,
  QA-profile, or human-review work.
- Treat `docs/rongzefu/document-writing-correction-scope.md` as part of the
  required correction scope for every Rongzefu document output, including
  structure hierarchy, fact/evidence chains, responsibility boundaries,
  standards, rectification closure, tone, tables, Word/PPT/Excel linkage,
  training, risk control, layout, and version checks.
- Treat `Actionable records` as historical log volume, and use `Current
  Actionable Files` to decide what still needs work in the latest file state.
- Treat `Historical known project warning count` as cumulative recurrence
  volume that grows with no-delta rechecks; use `Latest-state known project
  warning count` for the current project-warning scale.
- Treat `P1 OfficeCLI source install/regression` as a pending local-install
  handoff: the source fix exists in this fork, but active-binary QA should be
  rerun only after explicit installation approval.
- Read `Current Actionable Clusters` before diving into individual files so
  same-signal schema failures do not get misread as several unrelated defects.
- Treat `Current Actionable Files` as the post-filter queue of files that still
  need a real fix now; stable `fail-validation` history that already belongs
  under `Historical Regeneration Candidates` should not stay in that queue.
- Treat `Stable Repeated File Checks` as a signal that the same file was
  re-QA'd without a state change; do not read that as fresh progress unless a
  source, generator, or QA-rule change happened in between.
- Treat `Historical Regeneration Candidates` as stale files that are still
  failing validation after repeated unchanged QA passes; rebuild them from the
  current generator or latest editable source before opening a new OfficeCLI
  source-fix task.
- Treat `Files Modified Since Latest QA` as a stronger freshness signal than
  any old QA result for that path when the file changed more than the script's
  60-second post-QA grace window; rerun `scripts/rzf-office-qa` before trusting
  the logged status or moving the file into historical-regeneration handling.
- After rerunning QA for a modified logged file, run
  `scripts/rzf-summarize-issues --print` again and confirm `P0 QA coverage`
  no longer names that file before using the queue state.
- Do not move a file into `Historical Regeneration Candidates` only because it
  failed the same way twice; the file itself should already be old/stale before
  it leaves `Current Actionable Files`.
- If `validate` says `Required Types tag not found` but the package still
  contains `[Content_Types].xml`, route it as an OfficeCLI parser/source issue
  before blaming the Rongzefu editable source. The fork source now retries after
  normalizing a prefixed OPC manifest root such as `<ns0:Types>` on a temporary
  copy for read-only commands; until the user approves local installation, QA
  logs from the active binary may still show the old signal.
- Treat Word `settings.xml` validation failures involving invalid
  `mc:Ignorable` prefixes, undeclared compatibility prefixes, or unexpected
  settings children such as `w:zoom` as generator/template or repair-copy OOXML
  normalization work before opening an OfficeCLI parser task.
- Treat Word `document.xml` root-level `mc:Ignorable` failures the same way
  when the ignorable list references undeclared prefixes such as `w14` or
  `wp14`. These can surface after the fork gets past a prefixed
  `[Content_Types].xml` manifest, and should route to the Rongzefu generator or
  repair-copy layer rather than a new OfficeCLI source task.
- Treat dirty Word page fields such as `{ PAGE }` with cached-result warnings as
  project style warnings first; they usually indicate a Word re-render on open,
  not a delivery defect by default.
- Treat Word table-property schema failures involving `w:tblBorders`, `w:shd`,
  or missing `w:shd/@w:val` as generator/template OOXML defects before opening
  an OfficeCLI parser task.
- Treat Excel `text overflow` findings with `suggest.rowHeight`,
  `customHeight=false`, `height=auto`, or `autoFit=true` auto-fit suggestions as real layout
  work for the Rongzefu generator or workbook row heights, not as Chinese
  formal-document style noise. For non-merged rows with a fixed height, use
  `officecli set <file> '/Sheet/row[N]' --prop customHeight=false` or
  `--prop height=auto` or `--prop autoFit=true` to clear the explicit row height.
- Treat Excel `xl/styles.xml` schema failures where a `font` rejects a `color`
  child as an OfficeCLI validator compatibility boundary first. The fork source
  now normalizes SpreadsheetML font children on the validation clone only; until
  local installation is approved, active-binary QA logs may still show this
  signal and should route to `officecli-source` / install-regression.
- The Rongzefu helper scripts resolve their default log and summary paths from
  the repository itself, so they can be called from the workspace root without
  silently creating a second `.officecli-rzf/`.
- Read the generated summary from `.officecli-rzf/issue-summary.md`, or run
  `scripts/rzf-summarize-issues --print` when the current terminal session
  should display the Markdown directly.
- Treat `Recent Unlogged Office Files` in the summary as a to-do list for fresh
  artifacts that were created or updated after the latest logged QA pass.
- Treat `Recent Unlogged Backlog` as a second to-do list for workspace files
  that were modified shortly before the latest logged QA pass but never made it
  into `.officecli-rzf/issues.jsonl`.
- Ignore Office sample assets stored inside the repository itself when reading
  unlogged-file sections; those are reference materials, not live Rongzefu
  delivery artifacts.
- Ignore workspace Office outputs whose path clearly names another project,
  such as `紫樾府`; cross-project files should be checked in their own workflow,
  not counted as Rongzefu QA coverage gaps.
- Ignore Word temporary lock files whose names start with `~$`; those are
  editor byproducts, not Office deliverables.
- Ignore `自动审核备份/` copies in unlogged-file sections; those are QA
  byproducts, not fresh delivery files that still need logging.
- Ignore `.before_*`, `.pre_ooxml_repair`, and `_pre_xmlfix`
  repair-before-change copies in unlogged-file sections and live summary
  queues; those preserve the
  pre-repair state and should not be treated as delivery artifacts needing
  routine QA logging or current repair routing.
- Ignore Python/tempfile-style workspace scratch directories whose names match
  `tmp[a-z0-9_]{6,}`; those are transient extraction/copy workspaces, not
  delivery artifacts.
- After source changes, build the fork and prepare local installation with
  `scripts/rzf-install-local`; replacing the active local binary requires
  explicit approval.

## Iteration loop

1. Process the Office artifact with OfficeCLI.
2. Log schema, formatting, content, and workflow friction.
3. Classify the fix layer: OfficeCLI source, Rongzefu generator, QA profile, or
   skill docs.
4. Patch the right layer.
5. Build or validate locally.
6. Push the change to `XXTX-TOP/officecli-rongzefu`.
7. Use the updated local toolchain for the next Office artifact.
