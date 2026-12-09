# Research

Four reports written in November 2026, before and alongside the proof of concept. They are desk research: nobody was interviewed and no competing product was tested hands-on. Each report tags its claims by how they were checked (read from the page, seen only in a search result, or unverified), and each ends with a list of what could not be confirmed.

| Report | Question | Short answer |
|---|---|---|
| [01 Market landscape](01-market-landscape.md) | Who has tried version control, review or merge for spreadsheets and documents, and what happened to them? | The pieces exist separately. Review and approval reached scale in other fields; "version control for Excel" has repeatedly failed as a pitch. |
| [02 Use cases and differentiators](02-use-cases-and-usps.md) | Who would use this first, and for what? | Real-estate underwriting models going to an investment committee: two people edit, each change shows what it does to returns, a named person signs off. |
| [03 Technical architecture](03-technical-architecture.md) | How do you diff and merge `.xlsx` and `.docx` files correctly? | Align rows and columns to recover identity, classify every changed cell, merge three ways, and patch the original file instead of regenerating it. A short builder's version is in [03a](03a-poc-recommendations.md); the throwaway code behind it is in [technical-architecture-prototype](technical-architecture-prototype/). |
| [04 Why this does not exist yet](04-why-this-does-not-exist-yet.md) | The idea looks obvious. Why has nobody built it, or have they? | It has been tried many times. Merge has been on sale for a decade and stayed small, because people arrange their work so they never need it. Review of models is the open question, and AI agents editing files may be what changes it. |

The [product strategy](product-strategy.md) is the plan that was drawn from the first three reports on 26 November 2026: who it is for, what it does first and how it is sold. Read it with report 04, which revises its verdict.

## Reading order

Start with 04. It was written last, as an adversarial second look at 01, and it corrects several of 01's findings (see its "Corrections to the earlier report" section). Read 03 if you want to understand the engine in [`src/engine/`](../../src/engine/); the proof of concept follows its recommendations closely, with the differences noted in the app's own documentation.

## What to keep in mind

- Product facts come from vendors' own pages and are dated November 2026. Status, pricing and features will have moved.
- The reports disagree with each other in places. Where they do, 04 says so and gives the later finding.
- Market sizes, prices and rankings marked as estimates or judgement are exactly that.
