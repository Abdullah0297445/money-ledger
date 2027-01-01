# The sheet

The ledger is a Claude Sheet titled "Money ledger", owned by the person, with the tabs Balances, Net worth, Monthly, Vendors, Transactions, Parties, Prices and Settings. `L` stands for `uv run <skill folder>/scripts/ledger.py`, or `python3` in place of `uv run` where there is no `uv`.

Load the Claude Docs connector's `guide`, `read` and `update` tools, and the artifact tools that list artifacts and create one from a type. Call `guide` with `["topic.sheets"]` before the first call, and use the sheet's node id as it says. These instructions are long, so this work suits a subagent, and the same one for later steps.

**Find it.** List the person's own artifacts with "Money ledger" in the title. If several have those tabs, the person says which. If one exists but won't open, stop: a second ledger would split the records.

**Read it.** Note the revision that the first read gives. Then export: `read` with `ref {"object": "project", "id": "<sheet id>"}` and `payload {"export": {"format": "xlsx"}}`, and copy the saved file, by the exact path in the answer, to `ledger.xlsx` in the work folder. Export again after every write. Don't page through cells.

**Write to it.**
1. `write.json` is a list of edit lists. Send each, exactly as it stands, as the `edits` of one `applyEdits`, in order. The first `base` is the revision that `ledger.xlsx` was exported at, and each answer gives the next.
2. If the base is refused, someone edited the sheet. Send nothing more, export, and run `check` again.
3. Export, then run `L written ledger.xlsx write.json` (did every cell arrive as meant?) and `L verify ledger.xlsx` (do the sheet's totals equal the script's?). Put right any cell that `written` names. Columns J to M of Transactions and the four report tabs are formulas: never write over them to make a check pass.
4. Report `ok`, the revision, and the `people`, `assets`, `net_worth` and `months` that `verify` printed, or its `problems`.

**Set up a new one**, only when none exists.
1. Create an artifact from the Sheets type, titled "Money ledger". The answer gives the node id (`workbook_node_id`), and the revision is 1.
2. `L setup "<name>" "<currency>" <limit> <time zone> <locale>` prints four updates. The locale writes dates as the person's country does, such as `en-GB`. If it is refused, the refusal lists the ones to pick from. Send each update exactly as printed.
3. Read back the formulas in rows 1 and 2 of Monthly and Vendors and row 6 of Net worth, and compare them with the printed updates. `verify` can't test them until there are transactions.
4. Export, and write `answers.json` with the accounts, people and amounts owed today: `{"parties": [{"name": "Northbank", "kind": "Mine"}, {"name": "Alex", "kind": "Person"}], "extra": [{"date": "<today>", "source": "Opening balance", "sink": "Alex", "amount": 100, "category": "Opening balance"}]}`. Swap source and sink if the owner owes them. Something already owned goes in the same way, at what it cost: `{"source": "Opening balance", "sink": "Gold", "amount": 3000, "quantity": 1, "category": "Opening balance", "date": "<when it was bought, or today>"}`, with its party and unit. An account's opening balance comes with its first statement.
5. `L rows ledger.xlsx - answers.json write.json`, then write it as above.

**Upkeep.** A new category is a new line under Category in Settings, 21 lines at most. `Income` and `Opening balance` stay. Past row 10,000 in Transactions or row 1000 in Parties, give new rows the formats and the Kind dropdown of the rows above (`guide` topics `topic.sheets-formats`, `topic.sheets-dropdowns`).
