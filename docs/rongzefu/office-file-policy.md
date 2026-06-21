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
- Summarize accumulated issues with `scripts/rzf-summarize-issues`.
- After source changes, build and install the fork with
  `scripts/rzf-install-local`, then verify with `officecli --version` and the
  relevant Office files.

## Iteration loop

1. Process the Office artifact with OfficeCLI.
2. Log schema, formatting, content, and workflow friction.
3. Classify the fix layer: OfficeCLI source, Rongzefu generator, or skill docs.
4. Patch the right layer.
5. Build or validate locally.
6. Push the change to `XXTX-TOP/officecli-rongzefu`.
7. Use the updated local toolchain for the next Office artifact.
