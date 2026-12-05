# Headless wake: wake up brief

- **From:** assistant
- **To:** doc-review-pipeline
- **Opened:** 2026-12-05
- **Status:** open

The Chief of Staff woke this project's session headlessly at 12:21 (tools/wake.py),
with Ben's permission ("all eight, let them commit (Ben, 2026-12-05)"). That session could read files and use the tracker, and these extra permissions: Edit(PROJECT.md); Write(JOURNAL.md); PowerShell(git add PROJECT.md); PowerShell(git add JOURNAL.md); PowerShell(git commit *); PowerShell(git status*); PowerShell(git diff*),
nothing else. It finished; its report is below.
Next interactive session: read this, check the changes look right, and mark it done.

## The task it was given

> Convert this project's hand-kept status block into its first **wake-up brief** (the suite
> retired status blocks on 2026-12-04; Chief of Staff's design: `C:/Users/BKeilman/assistant/STANDARD.md`,
> section 1, "Wake-up brief").
> 
> 1. Read `PROJECT.md`, your `CLAUDE.md`, your journal or devlog if you have one, and
>    `python C:/Users/BKeilman/assistant/tools/tracker.py list --status all` for your items.
> 2. In `PROJECT.md`, replace the `## At a glance` section (and its *Updated* line, Current
>    state, Blockers and Next headings) with a `## Wake-up brief` section in exactly this shape:
> 
>    ```markdown
>    ## Wake-up brief
> 
>    *Updated 2026-12-05*
> 
>    **What it is:** one or two lines.
>    **Who asked and why:** the person, their words where possible, the purpose.
>    **Decisions:** - <decision> (why), newest last.
>    **Where it stopped:** two to four lines.
>    **To restart:** the first physical step.
>    ```
> 
>    Keep everything else in `PROJECT.md` as it is. Build the brief from what the status block
>    and your files already say; don't invent. Where you don't know something (e.g. who asked),
>    write "not recorded" rather than guessing.
> 3. **No dates, waits or blockers in the brief** (they're tracker items). If the status block
>    holds a deadline, wait or blocker the tracker doesn't have, add it to the tracker in your
>    scope (`add assignment|waiting_on|checkpoint ...`) before removing it from the file, and
>    list it in your report. Dates inside decisions ("decided 2026-11-04") are fine.
> 4. If you have no `JOURNAL.md` and no devlog, create `JOURNAL.md` with just the heading
>    `# Journal: <project>` and one dated line saying the journal started at the suite rewrite.
>    Don't backfill history.
> 5. Commit only these two files, staged by name (`git add PROJECT.md`, and `git add JOURNAL.md`
>    if you created it), with `git commit -m "Wake-up brief replaces the status block (suite rewrite)"`.
>    Don't stage anything else, and don't push.
> 6. Report: the brief as written, any tracker items you added, anything from the status block
>    you dropped and why, and anything that needs Ben.

## Its report

## Report for the Chief of Staff: sandbox/doc-review-pipeline

**Mostly done, with one gap.** The wake-up brief is committed as `0c6383f` (PROJECT.md only, not pushed). `JOURNAL.md` doesn't exist: the Write tool refused to create it, even though `Write(JOURNAL.md)` was in my permissions. The rule may only match a relative path, and the tool takes absolute paths only. The working tree is clean.

### The brief as written

> ## Wake-up brief
>
> *Updated 2026-12-05*
>
> **What it is:** an early prototype that batch-reviews Word documents (or `.msg`/`.eml` emails with `.docx` attachments) with Claude against editable prompt files, and writes results and cost per document to an Excel tracker.
> **Who asked and why:** not recorded. The README says it began as an internal tool for a peer review workflow, to triage policy drafts missing implementation steps.
> **Decisions:**
> - Original plan was Power Automate with a Copilot step (dropped: no Copilot at work, and no approved endpoint for a Claude step either).
> - Parked as a reference, not a base to extend as-is (Ben, 2026-10-25; it predates his current standards).
>
> **Where it stopped:** parked. Not installed or run on this laptop. Prompt-file design, email parsing and the tracker's lock fallback look reusable; the rest likely gets redone.
> **To restart:** read `pipeline.py` against `~/.claude/standards/SOLUTIONS_LAB_STYLE_GUIDE.md` and list what to keep and what to redo.

### Tracker changes
- **Project sandbox/doc-review-pipeline**, `wake_condition`: set to "The EOHHS sandbox is understood (shared-knowledge/eohhs-sandbox); then it goes on Ben's queue". This was the status block's only wait ("Nothing until the EOHHS sandbox is understood"). The project was already `dormant` with no wake condition, so I used that field rather than a separate waiting-on item.
- I added no items. The status block had no deadlines, and its Blockers section said "None."

### Dropped from the status block
- "Blockers: None": nothing to keep.
- The "first written by the portfolio level when the repo was cloned" note on the *Updated* line: it was about the old block itself.
- "Then it's on Ben's queue": moved into the wake condition.

### Needs Ben (or you)
- **The journal still needs creating:** `JOURNAL.md` with the heading `# Journal: doc-review-pipeline` and the line `- 2026-12-05: Journal started at the suite rewrite.` Then `git add JOURNAL.md` and commit. If you re-run this task, the Write permission probably needs to accept the absolute path.
- **Who asked for it isn't recorded.** If Ben knows who started the peer review workflow this came from, that belongs in the brief.
