# Excel copilot with open models: case study

[Versión en español](README.md)

A chat next to Excel that cleans, analyzes and audits spreadsheets without a paid add-in: **the AI model writes pandas code, the app validates it and dry-runs it in memory, a person sees what will change and decides, and every applied change is logged with its original value.**

> **The code hasn't been published yet.** This repository documents how it is built, with videos and screenshots of the program running in Excel. If you'd like to see the code or a live walkthrough, get in touch.

![The copilot cleans a sales sheet: preview, code and Apply](media/copiloto_demo.gif)

## Videos

https://github.com/user-attachments/assets/d5dab053-479e-4c62-a47b-9b587e322382

| Video | English | Español |
|---|---|---|
| Demo: cleanup, dashboard and interactive canvas (1 min 15 s) | [watch](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/demo_en.mp4) | [ver](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/demo_es.mp4) |
| From a messy sheet to the monthly review: where each value comes from (1 min 45 s) | [watch](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/auditoria_en.mp4) | [ver](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/auditoria_es.mp4) |
| From "not certified" to "certified": three months of sales in four requests (1 min 18 s) | [watch](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/certificado_en.mp4) | [ver](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/certificado_es.mp4) |
| Two files, the same exam: one isn't certified, the other is (2 min 54 s) | [watch](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/dos_casos_en.mp4) | [ver](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/dos_casos_es.mp4) |
| Not tied to any table: what Python reads before calling the model, on four different workbooks (5 min 27 s) | [watch](https://loaisigager.github.io/copiloto-excel-caso-de-estudio/media/videos/cualquier_tabla_en.mp4) | English only |

This is **test data**: the amounts are altered and the errors (duplicates, blanks, "N/A", extra spaces) were planted on purpose, so we know beforehand how many there are. Waiting times are sped up and marked ×N. The third video shows 18 checks because it was recorded before I added number 19, the one for values that stop appearing. The fifth uses four other workbooks, with synthetic data. The chat answers in the language of the question, Spanish or English; the animation above and some screenshots show it in Spanish.

## The problem

AI assistants for Excel tend to have two limits:

- **They tie you to a subscription and a vendor.** I wanted one that runs on open or low-cost models, where switching models means changing a couple of configuration lines.
- **It's hard to know what they did.** If an AI fills in thousands of cells, you need to be able to say where each value came from.

## In numbers

| | |
|---|---|
| Code | ≈7,100 lines of Python in 5 modules |
| Automated tests | 161, with no Excel, no Windows and no model calls |
| Quality checks | 19, using fixed rules and no AI |
| Test table | 24,352 rows × 12 columns |
| What the model sees when writing the code | A summary of the columns and 5 sample rows |

**Stack:** Python · pandas · xlwings (COM) · Flask + pywebview · VBA · OpenAI-compatible API · pytest · Ruff.

## How it works

The model never touches Excel. It works like a SQL chat, but with pandas:

```mermaid
flowchart LR
    A["Request in the chat"] --> B["Context<br/>columns, types, blanks,<br/>relationships and 5 rows"]
    B --> C["AI model<br/>writes pandas code"]
    C --> D["Validator<br/>AST, list of forbidden items"]
    D --> E["Dry run in memory<br/>on all the rows"]
    E -->|query only| F["Answer<br/>in the chat"]
    E -->|changes the sheet| G{"Preview<br/>a person decides"}
    G -->|Apply| H["Batched write<br/>to Excel"]
    G -->|Discard| I["The sheet<br/>stays the same"]
    H --> J["Log<br/>DecisionLog"]
    I --> J
```

1. **Context.** The app reads the table around the active cell and describes its columns. It also looks for relationships that hold in the data, such as `total = quantity × price`, and for values copied across rows, such as an order's freight repeated on each of its lines: adding it row by row would count it several times. It works this out from the data, with no hand-written list of columns.
2. **Code.** The model replies with pandas and with sheet tools: colors, formulas, charts, pivot tables, dashboard.
3. **Dry run.** The code runs on an in-memory copy. The app compares before and after, so it knows exactly which cells and rows would change.
4. **Decision.** Queries are answered right away. Changes to the sheet wait until someone clicks **Apply** or **Discard**, with the code available to read.
5. **Write.** Before writing, the app checks that the sheet is still the same as in the preview.

### An example: 240 quantities that said "N/A"

The request was "fix the N/A values in quantity", with no explanation of how. The app had already detected that total = quantity × price, so the model worked backwards: 29.65 ÷ 5.23 = 5.67. Checked against the original file, **all 240 match**.

## Audit: the AI doesn't decide who passes

The model helps with the cleanup, but the final exam is 19 checks written in Python: blanks, duplicates, mixed types, months with no data, totals that don't add up, conflicting values and products that stop appearing, among others.

The same exam, applied to two files:

| | Full file | Four months of the same file |
|---|---|---|
| Lines | 24,352 | 6,214 |
| Before cleaning | 10 of 19 checks to review | 5 of 19 to review |
| Duplicate rows deleted | 480 | 116 |
| Quantities recovered | 240 | 60 |
| Units filled in | 5,200 | 1,307 |
| Payment types filled in | 2,592 | 677 |
| After cleaning | **NOT CERTIFIED**: 6 to review | **CERTIFIED**: 19 of 19 |

The full file doesn't pass, and that is the right answer: it has months with no data and 308 payments nobody can infer. For the second one to pass, I left out 59 sales whose payment type can't be recovered.

- **Exceptions are explained by a person.** Asked to accept the months with no data, the copilot doesn't make up a reason: it asks for a written one.
- **`DecisionLog`** records every applied or discarded change: date, request, rule and code.
- **`DecisionLogCells`** records the original and the new value of every cell. Deleted rows are kept in full.
- **Figures in reports are checked.** Every number the model writes is looked up among those Python calculated; any that don't appear are listed at the end.

"Certified" means those 19 problems were not found, not that every value is true.

## Technical decisions

1. **Code instead of a menu of actions.** The first version chose from fixed actions (clean, fill, remove duplicates) and only handled what I had planned for. Now the model writes the logic for each request, and adding a capability means giving it one more tool.
2. **Two barriers for generated code.** A validator rejects `import`, file access, `eval` and other known routes, and nothing changes in the sheet without confirmation. It isn't a perfect sandbox, because the code runs in the same process; that's why the preview is the main protection.
3. **Batched writes.** Writing cell by cell over COM costs about 100 ms per call: filling 2,900 scattered cells took more than 5 minutes. Grouping cells that share a value brought it down to seconds.
4. **A simulated Excel for the tests.** It imitates the sheets, ranges and COM calls the engine uses, including some of their errors. That lets the 161 tests run on Linux in seconds.
5. **A single duplicate count.** Two reports gave different numbers because one ignored extra spaces and the other didn't. Now they all use the same function.

## Measured performance

With the 24,352-row table, Excel in a Windows virtual machine and DeepSeek V4.1 Flash:

| Step | Time |
|---|---|
| Read the table and prepare the context | ≈2.3 s |
| Model response | ≈4–5 s |
| Color ≈4,300 cells | ≈3 s |
| Fix "N/A" values and fill blanks in two columns | ≈8 s |

Everything runs on a machine with a 3rd-gen Core i3 and 16 GB of RAM, on Linux Mint. Only the model is in the cloud.

## Limits

- With a cloud model, the column summary, the sample rows and the latest chat messages leave the machine. The written report also sends the totals Python calculates or, if the sheet isn't a table, up to 300 rows. It also accepts a local server (Ollama, LM Studio), but I don't have measurements with one yet.
- It works with one table at a time: it doesn't join data across sheets.
- The log shows what changed, but it doesn't undo changes or keep the previous colors.
- The quality of the code depends on the model. The measurements and videos use DeepSeek V4.1 Flash.

## Screenshots

| | |
|---|---|
| ![Preview](media/capturas/vista_previa.png) Preview before applying | ![Dashboard](media/capturas/dashboard.png) Dashboard with native Excel charts |
| ![Canvas](media/capturas/lienzo.png) Interactive canvas with filters | ![Quality report](media/capturas/calidad.png) Data quality report |
| ![Not certified](media/capturas/no_certificado.png) The full file isn't certified | ![Certified](media/capturas/certificado.png) The four-month one is |
| ![DecisionLog](media/capturas/decision_log.png) `DecisionLog`: every decision and its rule | ![DecisionLogCells](media/capturas/decision_log_cells.png) `DecisionLogCells`: original and new value |

## What I learned

- **Good context goes a long way with a cheap model.** Telling the model that total = quantity × price, because the data already confirmed it, lets it correct instead of guess.
- **"Not certified" is also a good result.** Cleaning fixes the format; it doesn't bring back data that never arrived.
- **A zero can tell two stories.** A product with no sales in a month may be a real drop or missing data. The check flags it and a person decides.
- **Publishing improves the product.** The audit part grew out of Othmane Afif's "Zero Black Box" diagram. Keeping original values and flagging products that fall to zero came from Afif's comments on LinkedIn.

---

**German Ernesto Loáisiga Medina** · Web development, databases, AI and automation · Managua, Nicaragua · [github.com/loaisigager](https://github.com/loaisigager)
