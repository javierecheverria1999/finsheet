# Contributing

Thank you. The most useful things you can bring are a **wrong number**, a **false alarm** and a **formula it cannot read**. You do not
need to write code for any of them.

## Report a wrong number without sharing your file

Issues are public. Do not attach a real workbook or paste real figures.

1. Find the cell that is wrong and the cells its formula uses.
2. In a new workbook, type that formula and a few invented values, until you see the same difference.
3. Send that through the [wrong number form](https://github.com/javierecheverria1999/finsheet/issues/new?template=1-wrong-number.yml),
   with what Excel gives. A workbook that Excel itself has saved is best, because Excel's own answer is then in the file.

If you cannot reproduce it with invented values, describe the layout in words. That often is enough.

## Work on the code

```bash
git clone https://github.com/javierecheverria1999/finsheet
cd finsheet
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/pip install pytest xlsxwriter
PYTHONPATH=src .venv/bin/python -m pytest -q
```

On Windows, write `.venv\Scripts\python` for `.venv/bin/python`, and in PowerShell run `$env:PYTHONPATH = "src"` first.

It has to run on Python 3.9. Keep it small and readable, with no new libraries unless there is no other way. Claude Code reads
`CLAUDE.md` and knows how the parts fit together.

### Add an Excel function

1. Write it in `src/finsheet/runtime.py` as a function with Excel's name in capitals. That is all it takes to register it. `num`, `text`,
   `truth` and `Range` convert values the way Excel does. `fail("#N/A")` gives an Excel error.
2. Add cases to the list above `test_formulas_behave_like_excel` in `tests/test_explore.py`. **Take the expected values from Excel**, not
   from its documentation. Include empty cells, text where a number belongs, and an error as input.

A function that is right in most cases is worse than none: a formula that is not translated keeps Excel's value and is listed, while a
wrong one is believed.

### Add a check that finds problems

1. In `src/finsheet/findings.py`, give it a name and a title in `TITLES`, write a function that returns `Finding`s, and call it in
   `analyse`. Add the name to `WRONG` only if it can make a figure wrong. The detail is read by someone who is not technical.
2. Plant the problem in `demo/make_company.py` and add it to the expected list. The test fails if a check misses it or finds anything else.
3. Run it on real workbooks with `bench/real_files.py FOLDER`, and read what it finds. Say in the pull request how many you read and how
   many were false alarms. People stop reading a list that is often wrong, so a check that finds less and is right is the better one.

### Change what Claude does

Edit `.claude/skills/check-my-files/SKILL.md`. There is one copy, used both by a clone and by the plugin. Then try it on the example
company, and say in the pull request that you did.

### Change how it starts

`bin/finsheet` (Bash), `bin/finsheet.ps1` (PowerShell) and `bin/finsheet.cmd` (Command Prompt) only look for Python. `bin/launch.py` does
the rest. `FINSHEET_TEST_LAUNCHERS=1` adds the launcher tests to the others; they need the internet. GitHub runs them on Mac, Windows and Linux.

After changing the libraries in `pyproject.toml`, make `requirements.txt` again with the command at its top.

## Release a version

People who installed the plugin only get an update when the version changes. Change it in `pyproject.toml` and
`.claude-plugin/plugin.json`, and describe what changed for users in `CHANGELOG.md`. A test checks that the three agree.
Then tag the commit, such as `v0.2.0`, so that companies can stay on it.
