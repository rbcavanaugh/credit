# Build a CRediT author-contribution statement from the CRediT_Statement_Template.xlsx workbook.
#
# Usage:
#   source("credit_statement.R")
#   build_credit_statement("CRediT_Statement_Template.xlsx")
#
# Expects a workbook with a "Roles" tab (Category, Description, then one column per author) where
# each author's cell for each role is one of: "No", "Yes", "Lead", "Equal", "Supporting". Roles
# marked "No" are excluded. Roles marked "Lead"/"Equal"/"Supporting" get that degree appended in
# parentheses (e.g. "(lead)"); "Yes" is included with no parenthetical. Any author whose row is
# "No" for every single role triggers a warning, since a listed author with zero CRediT roles
# usually means a cell was missed rather than a deliberate choice.

library(readxl)

build_credit_statement <- function(path, roles_sheet = "Roles") {
  roles <- read_excel(path, sheet = roles_sheet)

  author_cols <- setdiff(colnames(roles), c("Category", "Description"))

  zero_role_authors <- character(0)

  author_statements <- vapply(author_cols, function(author) {
    vals <- trimws(tolower(as.character(roles[[author]])))

    included <- which(vals != "no")
    if (length(included) == 0) {
      zero_role_authors <<- c(zero_role_authors, author)
      return(NA_character_)
    }

    role_strs <- vapply(included, function(i) {
      category <- roles$Category[i]
      degree <- vals[i]
      if (degree %in% c("lead", "equal", "supporting")) {
        paste0(category, " (", degree, ")")
      } else {
        category
      }
    }, character(1))

    paste0(author, ": ", paste(role_strs, collapse = ", "), ".")
  }, character(1))

  if (length(zero_role_authors) > 0) {
    warning(
      "The following author(s) have no CRediT role selected (all \"No\") and were left out of the ",
      "statement: ", paste(zero_role_authors, collapse = ", "),
      ". Double-check whether a role was missed.",
      call. = FALSE
    )
  }

  author_statements <- author_statements[!is.na(author_statements)]
  paste(author_statements, collapse = " ")
}

# Allow running from the command line: Rscript credit_statement.R path/to/workbook.xlsx
if (sys.nframe() == 0 && !interactive()) {
  args <- commandArgs(trailingOnly = TRUE)
  if (length(args) < 1) {
    stop("Usage: Rscript credit_statement.R <path-to-workbook.xlsx>")
  }
  cat(build_credit_statement(args[1]), "\n")
}
