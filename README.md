# Passive Fund Construction

### Overview
This project constructs a passive superannuation fund designed to mimic the performance of the Straits Times Index (STI). Using Markowitz Mean-Variance Portfolio Theory, the project optimizes portfolio weights for a selection of Singapore and Australian equities and Treasury Bills. This work was developed for an actuarial science course and demonstrates key portfolio optimization principles with real-world data. The full project and its details are available on my web portfolio: https://quenstance.pages.dev/projects/passive-fund-construction/

### How to Use
This project was primarily developed using VBA within Microsoft Excel. To replicate the analysis, you will need:
* Microsoft Excel with the Solver add-in enabled.
* The raw data files containing historical weekly stock and bond prices.
* Instructions for replicating the VBA code and Solver configurations can be found in the TECHNICAL.md file.

### Methodology
This project employed a two-part methodology. First, a select group of stocks were chosen from the Straits Times Index constituents based on historical performance and sector representation. Second, using Markowitz Mean-Variance Portfolio Theory, the portfolio was optimized under various constraints (e.g., short sale allowances, sector caps, inclusion of international stocks and Treasury Bills). The full technical details, including mathematical calculations and VBA functions, can be found in the TECHNICAL.md file.

### Key Findings
The analysis revealed that allowing for short sales enabled the creation of more efficient portfolios, while constraints like disallowing short sales increased overall portfolio risk. The inclusion of international assets like the S&P/ASX200 and Treasury Bills significantly impacted the portfolio's risk-return profile, demonstrating the importance of diversification and asset class selection.

### Limitations
* The analysis is based on historical data up to September 2019 and may not be predictive of future market conditions.
* The model relies on classical assumptions of portfolio theory, such as normally distributed returns and rational investors, which may not hold in all market scenarios.
* The optimization is static and does not account for dynamic rebalancing or transaction costs.


## Last Update: Nov-2019

**Disclaimer:** This project was developed using technologies and methods prevalent back then. Users are advised to review and update the code for compatibility with current R versions and package dependencies.


## Author

**Quenstance Lau**
   * **Web Portfolio:** https://quenstance.pages.dev/
   * **LinkedIn:** https://www.linkedin.com/in/quenstance/
   * **GitHub:** https://github.com/quenstance