# finsheet

**Find what's wrong in your Excel files, fix it safely, and see every number that changed.**

Open this folder in [Claude Code](https://claude.com/claude-code) and say *"check my Excel files"*. Claude reads the reports,
ledgers, rotas and trackers you run on, works out how they fit together, and shows what it found on a page on your own
computer. You approve what you agree with. Claude makes those changes in copies, and code recalculates every formula it can to show
which figures moved and which did not.

![The page: what is wrong, what is proposed, and the figures before and after](docs/page.png)

*The company in the picture is invented.*

## Start

You need Claude Code with a Claude plan or API key, and Python 3.9 or newer. It is an early version, best for
someone who knows their spreadsheets and can judge whether a proposal makes sense.

```bash
git clone https://github.com/javierecheverria1999/finsheet
cd finsheet
claude
```

Then type **"check my Excel files, use the example company"**. For your own, put copies in `my-files` and say "check my Excel files".

What happens:

1. **Understand.** What each file is for, what people type or paste by hand, and how the files connect.
2. **Find.** Formulas typed over, totals that stop a row short, pasted figures that went stale, misspelled suppliers.
3. **Propose.** Improvements in plain words, each with the figures before and after where they can be worked out.
4. **You decide.** *Yes, do it*, *It's meant to be like that*, or *Not sure*. You can ask questions on the page.
5. **Implement.** Claude makes the approved changes in copies. You get the new files and a list of every figure that changed.

## What keeps it honest

- **The AI does no sums.** Code reads the formulas, finds the problems and calculates the figures.
- **Claims are checked.** A plan or a reply on the page is sent back if it contains a figure of 1,000 or more, or with decimals, that no tool returned. Plans must also cite cells that exist.
- **Originals are never changed.** Changes that would create new errors are refused.
- **It can still be wrong.** Code cannot check the AI's reasoning or tell a mistake from a deliberate choice. Read before you approve. This is not financial advice.

**What leaves your computer.** The page and the calculations run locally. The parts of your files that Claude reads are sent to
Anthropic, as in any Claude conversation. Make sure you are allowed to share them. To check files without any AI, run
`./finsheet explore FOLDER -o results/report`, then open `results/report/report.html`. After the first-time setup, that uses no internet.

## How well it works

| Test | Result |
|---|---|
| Invented company, 13 planted problems | all 13 found, no false alarms |
| Invented company, every formula recalculated | 972 of 972 give Excel's result |
| Invented company, the whole job done by Claude Opus 5.6 from "can you check my excel files?" | one run: 10 proposals; the 8 approved were made and the other 2 left alone. About $0.84 and 2 minutes of Claude's time |
| 150 real finance workbooks ([Finch](https://huggingface.co/datasets/FinWorkBench/Finch)) | 145 read, 5 too slow. 99.6% of 517,733 formulas translated; 498,098 of the 498,099 that could be compared match |
| 395 forum workbooks ([SpreadsheetBench](https://huggingface.co/datasets/KAKA22/SpreadsheetBench)) | all read. 79% of 27,397 formulas translated; 14,090 of 14,166 compared match |

Read these with care:

- The checks were developed on the invented company, so 13 of 13 shows that they work, not how they do on your files.
- Both real sets were also used to find and fix bugs. They are not unseen data. Most Finch formulas sit in a few large files.
- How many findings on real files are true problems **has not been measured**. Expect some harmless ones.
- Neither real set is a connected folder from one company. Public collections of those are scarce, so connections between files are tested only on the invented company.
- Nobody outside the project has used it on their own files yet.
- It can miss things. A clean result does not prove a file is right.

Reproduce with `bench/real_files.py FOLDER` on the downloaded workbooks.

## Not covered

Old `.xls` files, macros, pivot tables, Power Query, array formulas, table references and formulas that point at other workbooks' files. Formulas it cannot translate are listed and keep Excel's value. Charts and images are lost in the corrected copies.

## Other ways to use it

- `./finsheet explore FOLDER` writes a report and a Python version of the formulas, with no AI. `./finsheet fix FOLDER --only F1,F4` writes corrected copies.
- `./finsheet explore FOLDER --ai local --model-url URL --model NAME` uses a model on your own machine. This has only been tested against a stand-in server.
- `./finsheet serve FOLDER` offers the read-only tools to any assistant that supports MCP.
- `./finsheet convert FILE.xlsx` turns one profit and loss workbook, in English or Spanish, into a standard format.

## Inside

| File | Job |
|---|---|
| `.claude/skills/check-my-files` | how Claude does the job, step by step |
| `books.py`, `formula.py` | read workbooks and formulas |
| `findings.py`, `connections.py` | find problems and links |
| `runtime.py`, `pipeline.py` | recalculate and compare with Excel |
| `tools.py` | what the AI may look at |
| `delivery.py` | make approved changes in copies and list what moved |
| `app.py`, `client.py`, `data/app.html` | the page on localhost |

Works on macOS; written for Windows (with Git Bash) and Linux too, but not tested there.

MIT licence.
