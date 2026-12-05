# doc-review-pipeline — Project Status

## Wake-up brief

*Updated 2026-12-05*

**What it is:** an early prototype that batch-reviews Word documents (or `.msg`/`.eml` emails with `.docx` attachments) with Claude against editable prompt files, and writes results and cost per document to an Excel tracker.
**Who asked and why:** not recorded. The README says it began as an internal tool for a peer review workflow, to triage policy drafts missing implementation steps.
**Decisions:**
- Original plan was Power Automate with a Copilot step (dropped: no Copilot at work, and no approved endpoint for a Claude step either).
- Parked as a reference, not a base to extend as-is (Ben, 2026-10-25; it predates his current standards).
**Where it stopped:** parked. Not installed or run on this laptop. Prompt-file design, email parsing and the tracker's lock fallback look reusable; the rest likely gets redone.
**To restart:** read `pipeline.py` against `~/.claude/standards/SOLUTIONS_LAB_STYLE_GUIDE.md` and list what to keep and what to redo.
