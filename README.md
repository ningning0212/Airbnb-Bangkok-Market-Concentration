# Airbnb Bangkok: Market Concentration & Small-Host Strategy

Is a small Airbnb host in Bangkok competing in a market run by large operators, and how should that host respond? This project answers the question using **30,922 listings managed by 7,989 hosts** from the Inside Airbnb Bangkok snapshot (collection started 22 September 2026). The output is a business memo for a hypothetical existing small host.

*Group project, Advanced Data Analytics (IST4510). Authors: Ninh Ngọc Anh, Nguyễn Thị Thu Phương.*

![Supply concentration](outputs/fig02_concentration.png)

## Key findings

- **Supply is concentrated.** The top 1% of hosts manage 21.3% of listings, and the top 10% manage 56.7%. The Gini coefficient is 0.628. Hosts with 6 or more listings manage 62.9% of observed supply.
- **Raw prices are nearly equal.** The median nightly price is THB 1,609 for single-listing hosts and THB 1,614 for hosts with 6+ listings. The host-bootstrap 95% interval for the difference includes zero.
- **The adjusted price gap is modest.** After controlling for district, room type and listing characteristics, listings from 6+ hosts are priced about **8.8% lower** than single-listing hosts (95% CI −13.3% to −4.1%). The 6+ vs. 2–5 contrast is not statistically significant (p = 0.348).
- **Supply is geographically concentrated.** Vadhana, Huai Khwang and Khlong Toei hold 40.5% of listings, and large hosts manage 80.8% of listings in Huai Khwang.
- **Recommendation.** A small host should run a bounded, conditional pilot (experience improvements first when a fixable service issue exists) with clear KPIs, not blanket discounting or relocation.

These results describe listing management and advertised prices. They do not measure ownership, occupancy, demand or profitability. The full memo is in [`Airbnb_Bangkok_Team3_Final_Revised.pdf`](Airbnb_Bangkok_Team3_Final_Revised.pdf).

## Methods

- Concentration measures: top-1% / top-10% host shares, host-level Gini coefficient
- Group comparisons (1, 2–5, 6+ listings) of price and rating, Kruskal–Wallis tests, host-cluster bootstrap confidence intervals
- OLS regressions of log nightly price (M1–M3) with host-clustered standard errors, VIF and influence diagnostics
- Robustness checks: trimmed prices, dropping top 1% Cook's distance, entire homes only, continuous log host size
- District-level supply and price maps (GeoJSON)

## Repository structure

```
├── Airbnb_Bangkok_Team3_Analysis.ipynb   # main analysis notebook (11 code cells)
├── run_without_kernel.py                 # runs the notebook end-to-end without Jupyter UI
├── build_final.py                        # builds the .docx memo from the outputs
├── data/                                 # Inside Airbnb Bangkok snapshot (listings, neighbourhoods)
├── outputs/                              # tables (CSV), model summaries, figures, audit records
├── Airbnb_Bangkok_Team3_Final_Revised.pdf
├── Airbnb_Bangkok_Team3_Final_Revised.docx
└── REPRODUCIBILITY.md                    # detailed reproduction and verification notes
```

## How to run

Tested with Python 3.12.

```bash
pip install -r requirements.txt
python run_without_kernel.py   # executes the notebook and regenerates outputs/
python build_final.py          # rebuilds the memo
```

You can also open the notebook in Jupyter and select Restart & Run All. Keep `data/` and `outputs/` next to the notebook. See [REPRODUCIBILITY.md](REPRODUCIBILITY.md) for verification details.

## Data

Listing and neighbourhood data come from [Inside Airbnb](https://insideairbnb.com/), Bangkok, September 2026 snapshot, licensed under CC BY 4.0.

## Tools

Python (pandas, NumPy, SciPy, statsmodels, Matplotlib), Jupyter, python-docx
