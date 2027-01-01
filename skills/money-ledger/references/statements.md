# Statements that the script can't read

Usually scans, photos or unusual layouts. Turn each one into data exactly as the bank wrote it, without sorting or interpreting:

```json
{"statements": [{"account": "Northbank", "opening": 500.00, "closing": 480.00,
  "lines": [{"date": "2027-01-03", "text": "POS 4411 GREENLEAF GROCERS", "amount": -20.00}]}]}
```

- Parse with code (`pdfplumber`, `csv`, `openpyxl`) where there is text, so that no line is retyped. Use sight for photos and scans.
- `amount`: minus for money out, plus for money in. On a credit card, what is owed is a minus balance and a purchase is a minus line.
- `text`: the bank's full wording on one line, reference numbers included. Later lines are recognised by it.
- Every line counts: fees, taxes, reversals, and equal lines on one day. Leave out opening, closing and carried-forward rows and page totals.
- Check how dates are written (day first or month first) against the statement's period.
- `numbers`, beside `opening`, is a list of the account's own numbers as the statement shows them. Other statements name the account by these, which is how the two sides of a transfer are found. Leave it out if none is shown.
- `value`, beside `amount`, is for an account counted in its own unit, such as points or dollars: what that line was worth in the ledger's currency, if the statement shows it. If its statement shows only what was used, `opening` is what the ledger says it held, and `closing` is that less what was used.
- `account` is the party's exact name. If it is unknown, use the bank's name, without a number, and say so.

## A Splitwise export

In Splitwise, each group can be exported as a spreadsheet from its settings. A row has a date, a description, the full cost, and a column for each person: plus if they paid more than their part, minus if less. It becomes messages, not a statement, because what was paid is already on a bank's statement:

- Each expense is one message from the group (`Splitwise`, a Person) to the shop, for the owner's own part only. The owner's part is the cost less their column if it is plus, or their column without the sign if it is minus. Leave it out if that is 0. If several people paid one expense, ask.
- The file always holds the group's whole history. Take only the rows since the last one recorded. The first time, the owner's column added up to the day before is the group's opening balance.
- Leave out payments between people. They reach the ledger through the bank, as money from or to `Splitwise`.
- On an expense that the owner paid, the bank line goes to `Splitwise` in full.

Afterwards the balance of `Splitwise` has to equal the sum of the owner's column. If it doesn't, a payment is missing or went to a friend by name. Without an export, ask for two numbers: the balance that the app shows, and the owner's own part of each bill.

## Check it

Then `uv run <skill folder>/scripts/ledger.py balance <file>`, or `python3` in place of `uv run` where there is no `uv`. If it doesn't add up, a line is missing or misread. Look again, and never add a made-up line to make it fit. After two tries, report the difference and the pages in doubt.

Report one line for each statement: what `balance` printed, and the file.
