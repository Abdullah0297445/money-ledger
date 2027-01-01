# Money ledger

A personal money ledger you talk to. Send Claude your bank statements and messages. It records each movement of money once, asks only about what it can't tell, and answers questions such as:

- What did I spend last month, and on what?
- Who owes me money, and whom do I owe?
- How much goes to each shop?
- What am I worth today, counting gold, shares, property and foreign currency?

It is double-entry bookkeeping with plain names, packaged as a Claude plugin. The ledger itself is a private Claude Sheet in your own account. This repo holds no one's data.

## How it works

You record two things:

- **Party**: what money comes from or goes to. It is `Mine` (your accounts, cash, gold), a `Person` you settle up with, or `Outside` (shops, your employer, everyone else).
- **Transaction**: money moving once from a source to a sink, with an amount, a category and anyone else's share.

What a transaction means follows from its two ends:

| From | To | Meaning |
|---|---|---|
| Mine | Mine | Moved or converted, not spent |
| Mine | Outside | Spending |
| Outside | Mine | Income, or a refund |
| Mine | Person | Lending, or paying back. With a category, such as Giving, it was given and nobody owes it |
| Person | Mine | Borrowing, or being paid back |
| Person | Outside | They paid, and you owe your part |

Balances, monthly spending, shop totals, debts and net worth are all calculated from those.

Three ideas do most of the work:

- **The ledger is its own rulebook.** There are no rules to set up. For each new bank line, it finds past lines like it and does what you did then. If they differ, or there are none, it asks you.
- **A script decides what to ask**, so the same statement always brings the same questions. Nothing is saved until you reply.
- **Cost and value stay apart.** What you paid never changes. What it's worth is the quantity times the latest saved price, and a price change is never counted as income.

## What you need

- [Claude Code](https://code.claude.com/docs), signed in with a claude.ai account.
- The Claude Docs connector and artifacts turned on in that account. The ledger sheet lives there.
- [uv](https://docs.astral.sh/uv/). It fetches the Python version and packages the script needs. Without it, use Python 3.12 or newer with `openpyxl`, `pdfplumber` and `reportlab`.

## Install

In Claude Code:

```
/plugin marketplace add Abdullah0297445/money-ledger
/plugin install money-ledger@money-ledger
```

## Use

Say "I want to start tracking my money". It asks a few setup questions once, then creates your ledger. After that:

- **Attach a statement** (PDF, CSV, Excel or a photo) and say which account it is from. It first checks that the statement adds up, then sends one message with what it will record and what it needs to know.
- **Tell it things**: "Sam paid 60 for the electricity, half each", or "I bought 1 ounce of gold for 4,000 from Northbank".
- **Ask**: "who owes whom?", "what did I spend in January?", "what am I worth?"
- **Print**: a summary page for a month, or a statement for one person that hides your account names.

## Your data

- Statements and the script's working files stay in the folder you work in. `.gitignore` keeps them out of this repo.
- Claude reads what you send it, and the ledger is saved as a private sheet in your claude.ai account.
- If a statement is locked, it asks for an unlocked copy, never the password.

The figures are for keeping track. They are not investment or tax advice.

## What's inside

| Path | What it is |
|---|---|
| [SKILL.md](skills/money-ledger/SKILL.md) | How Claude runs the ledger |
| [ledger.py](skills/money-ledger/scripts/ledger.py) | Reads statements, decides what to ask, checks every total, prints pages |
| [sheet.md](skills/money-ledger/references/sheet.md) | How the sheet is set up, read and written |
| [statements.md](skills/money-ledger/references/statements.md) | What to do with a statement the script can't read |
| [setup.json](skills/money-ledger/references/setup.json) | The tabs and formulas of a new ledger |

## Licence

[MIT](LICENSE)
