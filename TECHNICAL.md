# Technical Details: Passive Fund Construction


### **Methodology**

#### **Data Collection and Pre-processing**
Historical weekly adjusted closing prices for 20 selected SGX stocks, the S&P/ASX200 (AXJO), and 3-month Singapore Treasury Bills (T-bills) were sourced from Yahoo Finance for the period February 2010 to September 2019. The continuously compounded weekly returns were calculated using the formula:
$R_t = ln(P_t/P_{t-1})$
where $R_t$ is the return at time t and $P_t$ is the price at time t. The annualized expected return and standard deviation were then calculated from the weekly data.

#### **Mean-Variance Portfolio Theory**
The portfolio optimization was conducted based on the Markowitz model. The objective was to minimize the portfolio's variance for a given target expected return.
The portfolio variance, $\sigma_p^2$, is given by:
$\sigma_p^2 = \sum_{i=1}^{n}\sum_{j=1}^{n} w_i w_j \sigma_{ij}$
where $w_i$ and $w_j$ are the weights of assets i and j, and $\sigma_{ij}$ is the covariance between the returns of assets i and j.

The portfolio's expected return, $E(R_p)$, is:
$E(R_p) = \sum_{i=1}^{n} w_i E(R_i)$
where $E(R_i)$ is the expected return of asset i.

The optimization problem was solved in Microsoft Excel using the **VBA Solver** add-in, with the following constraints:
* $\sum_{i=1}^{n} w_i = 1$ (weights must sum to 1)
* $E(R_p) = \text{Target Return}$ (e.g., 12%)
* $0 \le w_i \le 1$ for scenarios with no short sales allowed.
* Additional constraints were applied for specific scenarios, such as capping the total weight of real estate stocks at 25%.

#### **VBA Implementation**
The provided VBA code utilizes the **Solver** add-in to iteratively solve for the optimal portfolio weights. The code defines several macros, each targeting a different scenario and its specific constraints, such as `MacroSolverRestrictREstocks` and `MacroSolverRestrictShortSales`.

The code also uses array formulas to perform matrix multiplications for calculating portfolio variance and expected returns. Specifically, the `MMULT` function is used for matrix multiplication and `TRANSPOSE` for transposing the vector of weights, as seen in macros like `ArraysForMVF18`. The `SolverOk` function is used to define the optimization problem: setting the objective cell (e.g., minimizing variance), the target (minimum), and the cells to be changed (the portfolio weights). The `SolverAdd` function is used to add constraints, such as the sum of weights equaling one and the portfolio return matching the target.

This automated process allows for the efficient generation of the **Minimum Variance Frontier (MVF)** curves, demonstrating the trade-off between risk and return under each set of constraints.
