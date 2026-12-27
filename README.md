# word-redline

An agent skill that writes real tracked changes and comments in Word contracts, and accounts for
every change in the mark-up that comes back. Works with Codex and Claude Code. It uses only
standard Python (3.11 or later), so there is nothing else to install, and documents stay on your
computer apart from what your AI assistant reads.

Part of [somnoire](https://github.com/kevanwee/somnoire), a stack of skills for legal professionals.

## What it does

**Marks up a contract.** Ask for the edits in plain words. You get a copy of the contract with
tracked changes and comments under the name you choose, to accept or reject in Word.

- Only the words that change are marked, and new text keeps the format around it.
- New clauses take the numbering and style of their neighbours.
- The original file is never altered. Rejecting the changes gives back its text.
- If a quotation is missing from the contract or appears twice, nothing is written until it is fixed.

**Accounts for the other side's mark-up.** Every insertion, deletion, move, formatting change and
comment is listed with its clause number and author. The changes are then grouped into the
positions they represent, and a check fails until each one is in a group:

```
84 changes: 53 in 9 positions, 31 cosmetic, 0 unaccounted
```

**Finds changes made without tracking.** It rejects the tracked changes in the file you received
and compares what is left with the file you sent.

## Try it

> Mark up this services agreement for the customer. Cut the late-payment interest to 6%, ask for
> 30 days' notice before renewal, and add a comment asking why the audit right is needed.

> Here is what we sent and what they returned. Tell me everything they changed.

## Install

Copy `skills/word-redline` into your project's `.claude/skills/` or `.agents/skills/`.

## Commands

| Command | Result |
|---|---|
| `redline.py read file.docx` | Each paragraph with its clause number |
| `redline.py apply file.docx changes.json marked.docx --author "Name"` | A marked-up copy |
| `redline.py list file.docx` | Every tracked change and comment |
| `redline.py account file.docx groups.json` | The sum, and any change left out |
| `redline.py compare sent.docx received.docx` | Changes made without tracking |

See [SKILL.md](skills/word-redline/SKILL.md) for the format of a change and the limits.

## Test

```
python -m unittest discover -s tests -v
```

## Related

[playbook-as-code](https://github.com/kevanwee/playbook-as-code) assesses a contract against a negotiation
playbook and produces a change list that this skill can apply.

## Licence

MIT. See [LICENSE](LICENSE).
