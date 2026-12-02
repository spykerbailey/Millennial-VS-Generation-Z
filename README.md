# Millennials vs. Gen Z: Priced Out & Paycheck Stretched

**Author:** Bailey Spyker  
**Faculty Advisor:** Susan Mathews Hardy  
**Kennesaw State University | Analytics Day, Fall 2026**

## Project Overview

This project compares income, housing costs, and living
arrangements among Georgia Millennials ages 22–27 in 2010
and Generation Z adults at the same ages in 2024.

The analysis explores whether higher household income and
property values necessarily reflect greater financial
independence for young adults.

## Data Source

Data come from the U.S. Census Bureau’s American Community
Survey (ACS) one-year Public Use Microdata Sample (PUMS)
for Georgia in 2010 and 2024.

The four Excel workbooks used in the analysis are not
included because they exceed GitHub’s browser upload limit.

ACS data and documentation:
https://www.census.gov/programs-surveys/acs/microdata.html

## Data Preparation

- Selected Georgia adults ages 22–27 in each year.
- Matched person and housing records using household
  identifiers within each year.
- Counted each eligible household once in housing analyses.
- Retained each eligible young adult in person analyses.
- Adjusted income and housing amounts to 2024 dollars.

## Analysis and Visualizations

The SAS program produces:

- A stacked bar chart of home ownership and rental status.
- A stacked bar chart of relationships to the householder.
- A boxplot of annual household income among renters.
- A table comparing median renter household income and
  monthly gross rent, including percentage changes.
- Separate regression figures examining household income
  and property value in 2010 and 2024.

Manual Monte Carlo permutation tests use 10,000 repetitions
to evaluate differences in mean renter household income
and the regression slope within each year.

## Running the Code

1. Open `ANALYTICS_DAY_POSTER_ONLY.sas` in SAS Studio.
2. Place the four input workbooks in the same folder.
3. Update `project_root` near the top of the program to
   match that folder’s path on your SAS server.
4. Verify the filenames and worksheet names.
5. Run the entire program from the beginning.

The original workbooks are named:

- `Person Level 2010.xlsx`
- `Personal Level 2024.xlsx`
- `Housing Level 2010.xlsx`
- `Housing Level 2024.xlsx`

The program displays the figures and table in the SAS
Studio Results tab. No exploratory appendix is required.

## Interpretation and Limitations

Analyses are unweighted and describe two separate samples,
rather than following the same individuals over time.

Household income includes income from other household
members. Living in an owner-occupied home does not
necessarily mean the young adult owns it.

Adjusting for inflation does not capture a complete
household budget. Debt, everyday expenses, interest rates,
and local housing conditions were not included as
explanatory variables.

The income permutation test evaluates means, while the
comparison table reports medians. Its original sample
includes positive-income renters; the median table also
requires reported gross rent.

The regression analyses identify associations and do not
establish causation or test whether the two years’ slopes
differ.

Findings should be considered alongside outside research
when discussing young adults’ financial independence.

## Software

- SAS Studio
- SAS/STAT and ODS Graphics
- Microsoft Excel workbooks as data inputs
