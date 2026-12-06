# Exploring Data with skimr in R

## Project Overview

I used the `skimr` package to explore a course evaluation dataset.
My presentation shows how to get a quick overview of the full dataset
and then focus on specific variables, such as evaluation score, age,
and average beauty rating.

## What I Demonstrated

- Used `skim()` to summarize the dataset and check for missing values.
- Compared summaries for selected variables.
- Used `skim_without_charts()` to show the same summaries in a simpler format.

## Project Files

- [View the presentation slides](RPackage%20Presentation.pdf)
- [View the R script](R%20Package%20Presentation%20Script.R)

## How to Run

1. Download the R script and put `evals.csv` in the same folder.
2. In the RStudio Console, run `install.packages("skimr")` once if needed.
3. Run `source(file.choose(), chdir = TRUE, echo = TRUE)` and select
   `R Package Presentation Script.R`. The summaries appear in the Console.

[Back to my portfolio](../../README.md)
