# Corning (GLW) — Trading Comparables Analysis

A trading comps model for **Corning Inc. (NYSE: GLW)** against six US-listed connectivity and optical-components peers. A Python script pulls the market data and builds an Excel workbook that uses formulas throughout, going from inputs to multiples to peer statistics to an implied share price.

![Implied value football field](output/football_field.png)

## Key takeaways (closing prices, 1 Dec 2026)

| Multiple | Corning | Peer median | Corning vs. peers |
|---|---|---|---|
| EV / Revenue LTM | 6.4x | 6.8x | –6% |
| EV / EBITDA LTM | 26.6x | 26.6x | in line |
| EV / EBIT LTM | 41.0x | 36.1x | +14% |
| P/E LTM | 54.5x | 36.4x | +49% |
| P/E NTM | 31.4x | 21.3x | +47% |

- **On enterprise value, Corning is priced like its peers.** It trades in line on EV/EBITDA and slightly below on EV/Revenue.
- **On earnings, it trades at a ~50% premium.** The gap opens below EBITDA. Corning's EBITDA margin (24.1%) is in line with the peer median (23.3%). Its heavier D&A (about 8.5% of revenue) pulls its EBIT margin to 15.6%, below the peer median of 17.2%, so each dollar of earnings is priced higher.
- Applying peer median multiples gives a **blended implied price of ~$101**, compared with the $118.17 close (~14% below). The full 25th–75th percentile range is **$43–$179**.
- The peer set is dominated by AI data center names (Amphenol, Coherent, Lumentum, Ciena), which have re-rated sharply. Their median multiples are high, so a "fair" multiple for Corning depends on how much of it you treat as an AI optical business versus a diversified glass company.

| Method | Implied price (25th / median / 75th) | Median vs current |
|---|---|---|
| EV / Revenue LTM | $75 / $126 / $131 | +6% |
| EV / EBITDA LTM | $64 / $118 / $179 | 0% |
| EV / EBIT LTM | $49 / $103 / $145 | –13% |
| P/E LTM | $43 / $79 / $119 | –33% |
| P/E NTM | $65 / $80 / $89 | –32% |

## Peer set

| Ticker | Company | Why it's a comp |
|---|---|---|
| APH | Amphenol | Interconnect and fiber-optic connectivity; competes for data center and telecom spend |
| TEL | TE Connectivity | Connectors and sensors; similar industrial / communications end-markets |
| COHR | Coherent | Optical components and materials; exposed to data center optics |
| LITE | Lumentum | Optical and photonic components for cloud and telecom networks |
| CIEN | Ciena | Optical networking systems; a downstream customer of fiber demand |
| BDC | Belden | Cabling and network connectivity; smaller-cap comparison point |

Corning's Display and Specialty Materials segments have no clean US-listed peer. Japan-listed glass makers (AGC, Nippon Electric Glass) would be the natural addition for those segments.

## Workbook structure — `output/GLW_Trading_Comps.xlsx`

| Tab | Contents |
|---|---|
| **Inputs** | Price, shares, debt, cash, LTM revenue / EBITDA / EBIT / net income, LTM and NTM EPS, gross margin, plus the source for each row. Blue cells are hardcoded inputs. |
| **Comps** | Market cap, net debt, EV, five valuation multiples, three margins and leverage for every company. Below that, peer max / 75th / mean / median / 25th / min, with Corning excluded from the statistics. |
| **Implied Valuation** | Applies peer 25th / median / 75th multiples to Corning's metrics to get implied share prices, a blended value, and a chart. |

Formatting conventions: blue = input, black = formula, green = link to another tab. Negative or zero denominators show as `NM` and are left out of the statistics.

## How to run

```bash
pip install -r requirements.txt
python comps.py            # pulls live data from Yahoo Finance and rebuilds the workbook
python comps.py --offline  # rebuilds from the saved snapshot in data/peer_data.csv
```

To change the peer set, edit `PEERS` at the top of `comps.py`.

## Methodology

- **Enterprise value** = market cap + total debt − cash
- **EV-based implied price** = (Corning metric × peer multiple − net debt) ÷ shares outstanding
- **P/E-based implied price** = Corning EPS × peer multiple
- **P/E NTM** = share price ÷ consensus NTM EPS. NTM EPS is stored as the input, so the multiple updates correctly when the price changes.

## Data and limitations

- Share prices are closing prices on **1 Dec 2026** from Nasdaq.com historical quotes. LTM financials and consensus NTM EPS come from StockAnalysis.com statistics pages (the URL for each company is in `data/peer_data.csv`). Running `python comps.py` refreshes everything live.
- Multiples are LTM, except P/E NTM. Share counts are basic shares outstanding, not fully diluted (treasury stock method).
- Lumentum's LTM P/E is NM because of a GAAP net loss. Its EV multiples are still included.
- In live mode, Yahoo Finance doesn't provide LTM EBIT, so the script estimates it as operating margin × revenue.

## Possible extensions

- Add NTM revenue and EBITDA consensus to show forward EV multiples
- Fully diluted shares using the treasury stock method
- Add international glass peers (AGC, Nippon Electric Glass)
- A DCF cross-check of the implied range

---
*Built by Tanmay Singh, MSc Applied Finance, Singapore Management University. For educational purposes only; not investment advice.*
