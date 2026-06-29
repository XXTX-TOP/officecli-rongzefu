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
  the summary before opening a new source-fix task.
- Chinese formal letters can legitimately contain file-number spacing, signature
  alignment, mixed CJK/Latin filenames, and numbered clauses; those should be
  classified as project style warnings before treating them as source defects.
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
- `scripts/rzf-install-local` builds this fork and installs it as the local
  `officecli` when the .NET SDK is available.

## Documentation touchpoints

- `README.md` is the project-facing entrypoint and should be updated whenever
  the working loop changes.
- `docs/rongzefu/office-file-policy.md` states the default Office-file handling
  rule.
- `docs/rongzefu/officecli-gap-audit.md` records current shortcomings and the
  next set of improvements.
