# Is All Day Breakfast Working? McDonald's West & North Michigan

A consulting-style analysis of McDonald's All Day Breakfast launch (October 2015). It uses weekly sales from 64 restaurants in West and North Michigan over 189 weeks (Jan 2013 – Aug 2016). The question is whether the launch brought in new guests and profit, which stores benefited, and whether the effect will last.

📄 **Client briefing deck:** [All_Day_Breakfast_Client_Briefing.pdf](presentation/All_Day_Breakfast_Client_Briefing.pdf)

## Key Findings

| Finding | Number |
|---|---|
| Same-store traffic vs. prior year, 12 months before launch vs. 45 weeks after | **−5.5% → −1.8%** |
| Quarterly traffic vs. prior year, Q4 2015 vs. Q2 2016: the lift is fading | **+1.0% → −4.3%** |
| Stores whose traffic trend improved after launch | **49 of 64** |
| McMuffin units vs. prior year after launch | **+37%** |
| Average price: McMuffin vs. Big Mac | **$2.35 vs. $3.90** |

- **The lift is uneven.** Company-owned stores (+6.2 pts) and the lowest-income trade areas (+8.4 pts) gained the most, while the highest-income stores saw no gain. This explains the mixed franchisee feedback.
- **There is no clear cannibalization yet.** Beef items per 1,000 transactions held steady at about 490–520, so breakfast does not appear to be replacing burgers. Margin data is still needed to price the risk.
- **The data has gaps.** 98.4% of the data is complete. I found 253 store-weeks with conflicting traffic values and item totals that do not add up. These are documented and turned into specific data requests for the client.

## Slides

![Executive summary](docs/images/slide02.png)

![Traffic trend](docs/images/slide04.png)

![Store differences](docs/images/slide06.png)

<details>
<summary>More slides: product mix and price</summary>

![Product mix](docs/images/slide05.png)

![Price and cannibalization](docs/images/slide07.png)

</details>

## Method

- **Same-store year-over-year comparison:** each store-week is matched with the same store 52 weeks earlier, and only pairs where both weeks exist are kept. This removes the effect of stores opening or having missing data.
- **Before vs. after launch:** 12 months before the launch week (week ending Oct 10, 2015) are compared with the 45 weeks after.
- **Store lift:** each store's year-over-year change after launch minus its change before launch, in percentage points. Stores are then segmented by owner type, trade-area income and county.
- **Data-quality audit:** checks for missing rows, empty store-weeks, conflicting traffic values and whether item totals match the sum of their parts.

## My Role

Course project for ADSP 31016 at the University of Chicago. I built everything in this repository:

- The full analysis: data cleaning, the quality audit, same-store traffic and product-mix analysis, and store segmentation.
- `analysis/build_analysis_tables.py`, which rebuilds every number in the deck from the raw CSVs and exports them to an Excel workbook with traceable formulas.
- The client briefing deck.

## Reproduce

The course data (`McD Weekly Sales.csv`, `McD Restaurant Facts.csv`) is licensed for class use only, so it is not included in this repository.

```bash
pip install -r requirements.txt
python analysis/build_analysis_tables.py <folder containing the McD CSVs>
```

The script writes `analysis_tables.xlsx` and prints a check of the headline numbers.

## Tech Stack

Python (pandas, NumPy, openpyxl), Excel, PowerPoint
