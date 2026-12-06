#RPackage Presentation Script

# Load data
data_file <- "evals.csv"

if (!file.exists(data_file)) {
  stop("Put evals.csv in the same folder as the R script.")
}

evals <- read.csv(data_file, header = TRUE)

head(evals)

summary(evals)

# Install once if needed
# install.packages("skimr")

# Load package
library(skimr)

# Full dataset overview
skim(evals)

###Change number of significant figures displayed (default = 3)
options(pillar.sigfig = 2)

skim(evals)

# Focus on one variable
skim(evals, score)

# Select multiple variables
skim(evals, score, age, bty_avg)

# Summary without mini charts
skim_without_charts(evals, score, age, bty_avg)

# Save skim output summary as an object
skim_results <- skim(evals)
class(skim_results)
print(skim_results)

