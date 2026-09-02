# Rongzefu OfficeCLI maintenance

This fork is maintained for Rongzefu property-management Office workflows:
formal letters, rectification ledgers, inspection exports, photo-watermark
workbooks, and delivery-quality reports.

## Maintenance principle

Recurring Rongzefu work should improve the toolchain instead of staying as
one-off manual cleanup.

- All Rongzefu Office artifacts should be inspected and QA'd with OfficeCLI by
  default.
- If a rule is only project-specific, keep it in the local generator or wrapper.
- If a problem is useful for general OfficeCLI users, change OfficeCLI source.
- If the command works but the operating rule is easy to forget, update the
  relevant skill documentation.

## Current project learnings

- Generated Word letters must pass `officecli validate` before delivery.
- Template rewrites must preserve or normalize Word compatibility namespaces;
  invalid `mc:Ignorable` prefixes are treated as a generation bug.
- If an older generated `.docx` suddenly fails with undefined `mc:Ignorable`
  prefixes, rerun the current generator before blaming OfficeCLI source.
- If the same file stays `fail-validation` across repeated unchanged QA runs,
  treat it as a historical regeneration candidate and surface that status in
  the summary before opening a new source-fix task. It should remain visible
  under `Historical Regeneration Candidates`, not continue to inflate
  `Current Actionable Files`.
- That historical-regeneration routing needs a freshness gate: newly generated
  files that already repeated the same `fail-validation` result should stay in
  `Current Actionable Files` until the file itself is old enough to count as
  stale, otherwise active July failures get hidden too early.
- Read `Current Actionable Clusters` before file-by-file triage so several
  current failures with the same top-level signal are handled as one repair
  lane instead of several independent bugs.
- When `Files Modified Since Latest QA` appears, rerun `scripts/rzf-office-qa`
  for those paths, then regenerate the summary and confirm `P0 QA coverage` is
  clear before trusting the current repair queue. A logged file is only stale
  after the script's 60-second post-QA mtime grace window.
- `Historical known project warning count` is cumulative and will increase when
  a no-delta QA recheck repeats known project warnings. Use `Latest-state known
  project warning count` with `Current actionable files` for the current risk
  picture.
- For the recurring `2026-06-21` elevator letters, reproduce historical
  regeneration checks in `/private/tmp` before opening a new OfficeCLI bug.
  Example:
  `python3 - <<'PY'`
  `import sys; from pathlib import Path; sys.path.insert(0, '/Users/xiongshijie/Documents/融泽府问题汇总')`
  `import generate_daily_letters as gdl; import tools.generate_20260621_letters as mod`
  `Path('/private/tmp/rzf-regen-check').mkdir(parents=True, exist_ok=True); gdl.OUTPUT_DIR = '/private/tmp/rzf-regen-check'`
  `print(gdl.write_docx(mod.letters[0])[0])`
  `PY`
  then run
  `tools/officecli_rzf.sh validate '/private/tmp/rzf-regen-check/关于定期函告融泽府项目电梯前期问题统计情况的函_20260621.docx'`.
- Chinese formal letters can legitimately contain file-number spacing, signature
  alignment, mixed CJK/Latin filenames, and numbered clauses; those should be
  classified as project style warnings before treating them as source defects.
- Dirty Word page fields with cached results, such as `{ PAGE }`, should also
  stay in the QA profile unless the document shows a real pagination or field
  rendering failure after a normal Word open/update cycle.
- Word table-property validation errors around `w:tblBorders`, `w:shd`, or a
  missing `w:shd/@w:val` should route to the Rongzefu generator/template layer
  first because they indicate invalid OOXML table property ordering or
  incomplete shading attributes.
- Word `settings.xml` validation errors around invalid `mc:Ignorable` prefixes,
  undeclared compatibility prefixes, or unexpected settings children such as
  `w:zoom` should also route to the Rongzefu generator/template or repair-copy
  layer first.
- Excel `text overflow` findings with `suggest.rowHeight`,
  `customHeight=false`, `height=auto`, or `autoFit=true` auto-fit suggestions are real layout
  defects for generated workbooks; classify them as generator/layout work
  rather than human-review content decisions. For fixed-height, non-merged
  rows, OfficeCLI can clear the explicit height with
  `officecli set <file> '/Sheet/row[N]' --prop customHeight=false` or
  `--prop height=auto` or `--prop autoFit=true`.
- Excel `xl/styles.xml` validation failures where a font rejects a `color`
  child should route to the OfficeCLI source/install-regression lane first. The
  fork now normalizes SpreadsheetML font children on the validation clone only;
  do not rewrite the original workbook or open a generator fix unless the
  installed fork still reproduces the failure.
- If `officecli validate` says `Required Types tag not found` but the OOXML
  package still contains `[Content_Types].xml`, route that sample as an
  `officecli-parse-bug` / `officecli-source` issue before blaming the editable
  Rongzefu source. The current fork source normalizes prefixed OPC manifest
  roots such as `<ns0:Types>` only after that SDK failure and retries the open;
  read-only commands perform that retry on a temporary copy so source-file mtime
  stays stable. This is not active in `/Users/xiongshijie/.local/bin/officecli`
  until installation is explicitly approved.
- When a source-build or installed-fork regression gets past the manifest and
  then reports root-level `word/document.xml` `mc:Ignorable` prefixes such as
  `w14` or `wp14` are not declared, route the sample to the Rongzefu generator
  or repair-copy OOXML normalization lane.
- Rongzefu contract drafts can also contain stamp blocks, sign-date placeholders,
  and aligned signature lines with deliberate spacing; those should stay in the
  local QA profile unless they create a real delivery risk.
- Non-interactive shells may not load `~/.zshrc`; wrappers should resolve
  `/Users/xiongshijie/.local/bin/officecli` explicitly when needed.
- Replacing `/Users/xiongshijie/.local/bin/officecli` changes the active local
  toolchain and must not happen without explicit approval in the current thread.

## Expected change loop

1. Capture a real Rongzefu file or a minimized fixture.
2. Reproduce the failing OfficeCLI behavior.
3. Patch the source, skill, or local workflow.
4. Build and validate the affected Office artifact.
5. Push the branch to this repository for reuse.

## Automation entrypoints

- `scripts/rzf-office-qa <file...>` records OfficeCLI validation, issue output,
  text samples, QA status, actionability, and fix-layer hints to
  `.officecli-rzf/issues.jsonl`.
- `scripts/rzf-summarize-issues` turns the JSONL log into
  `.officecli-rzf/issue-summary.md`, including issue types, fix layers, and the
  improvement queue.
- The summary includes `Automated Improvement Plan`, which converts the file
  writing/QA record into a prioritized maintenance route across QA coverage,
  OfficeCLI source, Rongzefu generators, QA profile, and human review.
- The summary also repeats the document-writing correction scope from
  `docs/rongzefu/document-writing-correction-scope.md`, so recurring quality
  issues across structure, evidence, responsibility, standards, closure,
  tone, ledgers, Word/PPT/Excel linkage, training, risk, readability, and
  version control stay in the repair lane.
- The summary now distinguishes post-cutoff unlogged files from recent backlog:
  `Recent Unlogged Office Files` is for artifacts newer than the latest logged
  QA pass, while `Recent Unlogged Backlog` catches workspace artifacts modified
  shortly before that cutoff but never logged.
- The summary also treats `Files Modified Since Latest QA` as a blocking
  freshness gap when the file mtime is more than 60 seconds newer than that
  path's latest QA record. A maintenance run should close that gap with a new
  QA record and a second summary pass before deciding source, generator, or
  QA-profile work.
- Workspace discovery and live summary queues should ignore backup-only
  artifacts, including `~$` Word temporary lock files, `自动审核备份/` copies,
  `.before_*` snapshots, `.pre_ooxml_repair` snapshots, and `_pre_xmlfix`
  repair-before-change files, known non-Rongzefu project outputs such as
  `紫樾府`, plus `tmp[a-z0-9_]{6,}` scratch directories, so current counts stay
  focused on real deliverables while historical log evidence remains preserved.
- `scripts/rzf-install-local` builds this fork and installs it as the local
  `officecli` when the .NET SDK is available.

## Documentation touchpoints

- `README.md` is the project-facing entrypoint and should be updated whenever
  the working loop changes.
- `docs/rongzefu/office-file-policy.md` states the default Office-file handling
  rule.
- `docs/rongzefu/officecli-gap-audit.md` records current shortcomings and the
  next set of improvements.
