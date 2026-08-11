# Run credit_statement.R against the sample workbooks in this folder and print the results.
#
# Usage: Rscript test/test.R (or source from within the RStudio project)

library(here)

source(here("credit_statement.R"))

test_files <- c(
  "fewer than 8 authors, Lead/Equal/Supporting only" = "test_lt8_authors_degrees.xlsx",
  "exactly 8 authors, Yes/No only"                   = "test_8_authors_yesno.xlsx",
  "more than 8 authors, mixed options + a warning"   = "test_gt8_authors_mixed.xlsx"
)

for (label in names(test_files)) {
  path <- here("test", test_files[[label]])
  cat(strrep("=", 70), "\n")
  cat(label, "\n")
  cat("File:", test_files[[label]], "\n")
  cat(strrep("-", 70), "\n")

  result <- withCallingHandlers(
    build_credit_statement(path),
    warning = function(w) {
      cat("WARNING:", conditionMessage(w), "\n\n")
      invokeRestart("muffleWarning")
    }
  )

  cat(result, "\n\n")
}
