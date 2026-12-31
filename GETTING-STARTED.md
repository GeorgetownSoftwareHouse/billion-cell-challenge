# Billion Cell Challenge — Getting Started with Zen and Flow

Last updated: December 31, 2026

## The path at a glance

You build your model in Excel on a small sample and test it on Flow, then GSH runs the same model on Flow against the full official data. You never need to fit a billion cells into Excel.

1. **Get the data** from the Challenge’s public GitHub repository: a sample that fits in Excel, and the official full dataset.
2. **Design in Zen.** Build the model in Excel with the free Zen add-in, using PebbleScript directives in place of lookups, pivots and macros. Test it on the sample until the answers look right.
3. **Compile.** Zen compiles your workbook into a model (a “pebble”) and tells you about anything that won’t run. Fix it until it compiles cleanly, then test it on the Challenge test Flow server, which every registered entry can use.
4. **Run on Flow.** Test your model and workflow on the shared test Flow server. When the model is ready, request a full-scale run and GSH runs it against the official data. You get back the cells processed and a run ID.
5. **Submit** the run ID and your write-up on the Global Excel Summit’s Submission form.

**Get on Flow in your first week.** Each challenge folder in the repository has a starter model (`…/starter/`): a small model that reads the sample, with one step left for you to finish. Finish the missing step, press Validate and then Execute in Zen, and check your result against the answer in the starter’s README. Then publish it to the Challenge test Flow server, a shared server with limited memory for testing your model and workflow on the sample. Every registered entry can use it, one run at a time, and test runs stop after 5 minutes. Then grow the starter into your model, or start fresh, running on Flow early and often: problems that only show up at full scale are much easier to fix in February than in late March. When you’re confident your own model is correct and it runs on the complete sample on the test server within 5 minutes, request a full-scale run. The last day to request one is March 12, 2027, and every entry that requests one by then gets at least one full-scale run before submissions close. Runs are made in the order requests arrive, so request early.

If you get stuck at any step, ask in the Q&A group (see Getting help).

## Before you start

| You need | Where to get it |
| --- | --- |
| Microsoft Excel (desktop or Excel on the web) with add-ins allowed | Your own Microsoft 365 account; some work accounts block add-ins, so check with your IT team or use a personal account |
| A free Zen account | Sign up yourself, free, at www.pebblestream.com/zen; use the same email when you register on the Global Excel Summit’s Entry form |
| The Zen add-in | Follow the install steps at docs.pebblestream.com |
| Access to the Challenge Flow server | Comes with registration: the shared test server (limited memory, one run at a time, runs stop after 5 minutes), with your sign-in emailed within 1 business day. GSH makes your full-scale runs on the official data on request; you sign in with a one-time code sent to your email |
| A GitHub account (optional) | Only needed to post in the Q&A group; downloading the data needs no account |

No programming is needed. If you can build a model with formulas across several worksheets, you have the skills to enter.

## Get the data

All Challenge data lives in one public GitHub repository: [github.com/GeorgetownSoftwareHouse/billion-cell-challenge](https://github.com/GeorgetownSoftwareHouse/billion-cell-challenge). Anyone can download it without signing in.

| Folder | What it holds | Size |
| --- | --- | --- |
| `challenge-1-flights/` | How far one late flight spreads (US airlines) |  |
| `challenge-2-payments/` | Industry payments and prescribing (clinicians coded) |  |
| `challenge-3-nyc-trips/` | NYC congestion pricing (taxi and ride-hail trips) |  |
| `challenge-4-weather/` | World weather (daily station readings) |  |
| `challenge-5-wikipedia/` | World attention (Wikipedia daily page views) |  |
| `…/sample/` (in each folder) | A sample that fits in Excel, for building and testing your model | Under 40,000 rows per file |
| `…/starter/` (in each folder) | A starter exercise: a small model with one step to finish, which earns test access to Flow |  |
| `…/README.md` (in each folder) | Where the data comes from, its license, what each column means, and known quirks |  |
| Releases page | The official full datasets, split into files, with checksums | About 100 to 300 million cells per challenge: several million rows |

**Sample vs official data.** The sample has exactly the same columns as the official data, so a model that works on the sample works on the full data. Judges only accept results from runs on the official data.

**Don’t change the official data.** Do any cleaning or adjusting inside your model, where judges can see it. The official files are fixed for the Challenge; if GSH ever corrects one, the Releases page and the Q&A group will say so.

**Large files.** The official files are too big for Excel. Don’t open them in Excel. GSH runs your model against them on Flow (Step 3); you can download them to explore, but you don’t have to.

**People are coded, not named.** In the healthcare data, every clinician’s name and NPI is replaced with a code, such as `C-000123`. The same code is used in both the payments and prescribing files, so you can still join them. Location is given only as the state, the first three digits of the ZIP code (written like 021xx so Excel keeps the zero) and whether the area is metropolitan, micropolitan, a small town or rural. Drug and device companies keep their real names. Don’t try to work out who a coded clinician is, by matching against the original public data or any other way: doing so disqualifies the entry.

**Bringing your own data.** You may add other data that is publicly available and free to use, for example airport locations to join weather readings to flights. You may explore every dataset, but you submit for one challenge: keep that challenge’s official dataset at the center of the entry (the others count as added data), cite every added source on the Submission form, and include the added data in your Flow run so judges can rerun it. Don’t add personal information about private individuals.

## Step 1: Design your model in Zen

Build the model in Excel the way you normally would: inputs on some worksheets, calculations on others, results at the end. Zen adds directives that do the heavy lifting.

**Set up the workbook.**

1. Put each sample file on its own worksheet, named after the file (for example `Flights`). Keep the column headers exactly as in the file.
2. Use plain worksheets, not Excel Tables, with one header row and the data directly below it: no blank columns, no merged cells, no notes off to the side.
3. Add a worksheet for each step of the logic, each one reading from earlier worksheets. Most good models have 5 to 15 worksheets.

**Add directives.** PebbleScript directives tell Pebble Stream what a worksheet does. You write them in an Excel comment (a threaded comment, not a note) on a header cell, each starting `pebblestream:`. The ones you’ll use most:

| Instead of… | Use the directive | What it does |
| --- | --- | --- |
| XLOOKUP, VLOOKUP, INDEX/MATCH | `join` | Brings in matching rows from another worksheet |
| Pivot tables, SUMIFS | `group` with `sum`, `average`, `min`, `max` | Totals or averages by key |
| Filters and sorting by hand | `filter`, `sort` | Keeps the rows you want, in the order you want |
| Copying formulas down by hand | `match-rows`, `stop` | Fills formulas down for as many rows as the data needs |
| Every combination of two lists | `cartesian-product` | Pairs every row of one sheet with every row of another, e.g. every zone pair with every hour of the week |
| Eyeballing for bad data | `unique`, `allowed-values`, `warn`, `fail` | Flags duplicates, unexpected values and broken assumptions |

The full list and syntax are in the directive reference at docs.pebblestream.com. Use only the directives your model needs: judges reward the simplest design that works, not the number of directives.

**Avoid what Pebble Stream can’t run:** circular references, `INDIRECT`, dynamic array formulas, and `LN` (use `LOG` instead). Also avoid `TODAY()` and `NOW()`, because a model that changes with the clock can’t be checked.

**Test on the sample.** Open the Zen panel. Its canvas shows how your worksheets feed each other. Press **Execute** to run the model on the sample in Excel. Check the results by hand on a few rows, and add `fail` or `warn` checks for anything that should never happen (for example, a flight that arrives before it departs).

## Step 2: Compile and validate

Compiling turns your workbook into a model that can run anywhere, at any size. Zen compiles inside Excel when you press **Validate** in the Zen panel. (**Execute** validates first too.) A model that validates cleanly in Zen will compile on Flow, because both use the same compiler.

Validation lists every problem it finds, with the worksheet and cell. The ones newcomers hit most:

| Message is about… | Usual cause | Fix |
| --- | --- | --- |
| Circular reference | A worksheet reads, directly or indirectly, from itself | Split the step into two worksheets so data flows one way |
| Missing header or blank column | An empty column or a column with no header inside the data | Give every column a header and remove empty columns |
| Table found | The data is an Excel Table | Convert the Table to a normal range (Table Design > Convert to Range) |
| Unsupported function | A formula uses something Pebble Stream can’t run | Rewrite it with supported functions, or use a directive |
| Undeclared column | A directive writes to a column that has no header | Add the header for that column |
| Directive can’t be combined | Two kinds of directive that can’t share a worksheet, such as `match-rows` with `join` | Move one of them to its own worksheet |
| PebbleScript error | A typo in a directive or its arguments | Check the spelling against the directive reference |

When validation passes and Execute gives the right answers on the sample, the model is ready for Flow. Once you’re confident your own model is correct, and it validates and runs correctly on the full sample, request a full-scale run by March 12, 2027 (see Step 3). GSH checks only that it runs, not your approach. You can keep improving the model afterwards.

## Step 3: Test on Flow, then run on the official data

Flow runs your compiled model in the cloud, with no row limit. You test your model and workflow on a shared test server; GSH runs it against the official data on a larger server and sends you the results and a run report.

1. **Connect.** In the Zen panel, add the Challenge test Flow server, billion-cell-challenge.flow.pebblestream.com, and connect. Sign in with the one-time code emailed to you.
2. **Test your workflow.** Publish your compiled model and run it on the sample. Flow records each upload as a new version, with the date, time and author. Each entry runs one test at a time; more runs wait in a queue. The test server has limited memory and stops any run after 5 minutes.
3. **Check the run time.** Run the model on the complete sample. It must finish within the 5-minute limit before you can request a full-scale run, because its time on the sample predicts its time on the official data. Full-scale runs that take longer than 2 hours are stopped.
4. **Request a full-scale run.** Choose the model version on the test server and request a run by emailing support@pebblestream.com with your entry name, your challenge number and the model version’s 64-character id. You don’t upload the official data: GSH runs your model against it, in the order requests arrive. Each entry gets 3 full-scale runs in total, more if the queue allows, and every entry that requests one by March 12, 2027 gets at least one.
5. **Read the run report.** GSH sends you the run ID and run report. It shows the cells computed and the time taken for each worksheet, plus the total. Your total must be at least 1,000,000,000. It counts every value your model reads, calculates and writes in every spreadsheet the run executes, so the official data itself is smaller than that.
6. **Note the run ID.** You’ll enter it on the Submission form. Judges use this exact model version and run.

**If a run fails,** Flow returns an errors file listing what stopped it, such as a `fail` check that fired or a value your model didn’t expect. Fix the model in Zen, test it on the sample again, publish a new version and ask for another run. Data quirks that only show up at full scale are common, and handling them well earns modeling points.

**Fair use.** The test Flow server is shared by every entrant. Run on the sample in Zen until the model is right, and use the test server to check your workflow. Be a good sport: any activity that harms the health of the servers, such as runs built to exhaust memory or time, or repeated automated requests, can cost your entry its access. Efficiency is also a quarter of the score: judges reward models that run the full data quickly and cleanly, without wasted steps or repeated reruns. Prizes go to the best use of Pebble Stream, so reach your conclusions inside the model rather than in a separate tool. Each entry gets 3 full-scale runs in total, each stopped after 2 hours.

## Getting help

Ask questions in public so everyone benefits from the answers. Entrants are spread across many time zones, so support is written rather than live: GSH staff answer in the Q&A group within one business day. When the same problem comes up more than once, GSH records a short screencast that walks through the fix, pins it in the Q&A group and adds it to the Pebble Stream documentation.

| Where | Use it for |
| --- | --- |
| **Q&A group:** the Discussions tab of the Challenge repository, [github.com/GeorgetownSoftwareHouse/billion-cell-challenge/discussions](https://github.com/GeorgetownSoftwareHouse/billion-cell-challenge/discussions) | Questions about Zen, directives, compiling, Flow and the data. Search first; your question may already be answered. |
| **Announcements:** pinned at the top of the Q&A group | Data corrections and rule clarifications. Watch the repository to get these by email. |
| **support@pebblestream.com** | Account or sign-in problems, and anything you can’t share in public |
| **The Global Excel Summit** at \[Summit contact email\] | Questions about the Entry and Submission forms |

**Ground rules for the Q&A group.** Ask about methods and tools, not answers. Don’t post your model, findings or code that gives away your approach before submissions close. Be kind to newcomers; many entrants are using Zen for the first time. GSH may remove posts that break these rules.

## Checklist before you submit

- [ ] The model validates in Zen with no errors.
- [ ] Execute on the sample gives answers you’ve checked by hand on a few rows.
- [ ] The model has `fail` or `warn` checks for data that should never occur.
- [ ] The version you want judged is published to the test Flow server and has had a full-scale run.
- [ ] GSH’s run of that version on the official data finished, with at least 1,000,000,000 cells in the run report.
- [ ] You have the run ID of that run.
- [ ] The write-up (up to 1,500 words) covers the question, method, findings and limits.
- [ ] Challenge 2 only: you haven’t tried to identify any coded clinician or patient, and no result could identify one.
- [ ] Every team member has read the Official Rules.
- [ ] Submitted on the Global Excel Summit’s Submission form before 23:59 UK time (6:59 p.m. ET) on March 30, 2027.
