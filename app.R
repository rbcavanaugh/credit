# CRediT Statement Builder — a minimal Shiny app.
#
# Upload a filled-in CRediT_Statement_Template.xlsx (Roles tab) and get back a publication-ready
# CRediT author-contribution statement, ready to copy/paste into a manuscript. Also offers the
# blank template for download.

library(shiny)
library(readxl)

# Base64-encoded copy of CRediT_Statement_Template.xlsx, served as a client-side
# data: URI download link instead of a server downloadHandler (which does not route
# reliably through shinylive's service-worker proxy inside the WebAssembly sandbox).
TEMPLATE_B64 <- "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"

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

  author_statements <- author_statements[!is.na(author_statements)]
  statement <- paste(author_statements, collapse = " ")

  list(statement = statement, zero_role_authors = zero_role_authors)
}

ui <- fluidPage(
  tags$head(
    tags$script(HTML("
      function copyStatement() {
        var el = document.getElementById('statement_box');
        var text = el ? el.innerText : '';
        navigator.clipboard.writeText(text).then(function() {
          var btn = document.getElementById('copy_btn');
          if (!btn) return;
          var original = btn.innerText;
          btn.innerText = 'Copied!';
          setTimeout(function() { btn.innerText = original; }, 1500);
        });
      }
      // If someone selects the statement text and copies it manually (Ctrl/Cmd+C) instead of
      // using the button, force the clipboard to plain text so it doesn't carry the white
      // inline color into apps like Word/Google Docs (which would paste as invisible white-on-white).
      document.addEventListener('DOMContentLoaded', function() {
        var el = document.getElementById('statement_box');
        if (!el) return;
        el.addEventListener('copy', function(e) {
          var selection = window.getSelection().toString();
          if (!selection) return;
          e.preventDefault();
          e.clipboardData.setData('text/plain', selection);
        });
      });
    ")),
    tags$style(HTML("
      /* Matches the csd-stats site's superhero dark theme (background, text, accent). */
      html, body, .container-fluid { background: #0f2537 !important; color: #ebebeb; }
      h4 { color: #ebebeb; }
      a { color: #df6919; }
      .well { background: rgba(255,255,255,0.05); border: 1px solid rgba(255,255,255,0.15); color: #ebebeb; box-shadow: none; }
      .form-control, .form-control[readonly], .form-control:disabled {
        background: rgba(255,255,255,0.08) !important; border: 1px solid rgba(255,255,255,0.25); color: #ebebeb !important; opacity: 1;
      }
      .form-control::placeholder { color: rgba(235,235,235,0.5); opacity: 1; }
      .form-control:focus { background: rgba(255,255,255,0.12) !important; color: #ebebeb !important; box-shadow: none; }
      .btn-default { background: #3b4d5b; border: 1px solid rgba(255,255,255,0.2); color: #ebebeb; }
      .btn-default:hover, .btn-default:focus { background: #4a5f70; border: 1px solid rgba(255,255,255,0.3); color: #ebebeb; }
      .input-group-btn .btn { background: #3b4d5b; border: 1px solid rgba(255,255,255,0.2); color: #ebebeb; }
    "))
  ),
  sidebarLayout(
    sidebarPanel(
      tags$a(
        href = paste0(
          "data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,",
          TEMPLATE_B64
        ),
        download = "CRediT_Statement_Template.xlsx",
        class = "btn btn-default",
        icon("download"), " Download blank template"
      ),
      br(), br(),
      fileInput("workbook", "Upload completed workbook (.xlsx)", accept = ".xlsx")
    ),
    mainPanel(
      uiOutput("warning"),
      div(
        style = "display:flex; align-items:center; justify-content:space-between;",
        h4("CRediT statement", style = "margin:0;"),
        tags$button(
          id = "copy_btn", class = "btn btn-default", onclick = "copyStatement()",
          tags$span(icon("copy"), " Copy to clipboard")
        )
      ),
      div(
        id = "statement_box",
        style = paste(
          "font-family: -apple-system, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif;",
          "font-size: 15px; line-height: 1.6; white-space: pre-wrap; word-wrap: break-word;",
          "background: rgba(255,255,255,0.05); border: 1px solid rgba(255,255,255,0.15); border-radius: 6px;",
          "padding: 16px; margin-top: 10px; min-height: 80px; color: #ebebeb;"
        ),
        uiOutput("statement")
      )
    )
  )
)

server <- function(input, output, session) {
  result <- reactive({
    req(input$workbook)
    tryCatch(
      build_credit_statement(input$workbook$datapath),
      error = function(e) list(statement = paste("Could not read that file:", conditionMessage(e)),
                                zero_role_authors = character(0))
    )
  })

  output$warning <- renderUI({
    r <- result()
    if (length(r$zero_role_authors) == 0) return(NULL)
    div(
      style = "background-color:#fff3cd; border:1px solid #ffe69c; color:#664d03; padding:10px; border-radius:4px; margin-bottom:15px;",
      strong("Warning: "),
      sprintf(
        "%s had no CRediT role selected (all \"No\") and were left out of the statement below. Double-check whether a role was missed.",
        paste(r$zero_role_authors, collapse = ", ")
      )
    )
  })

  output$statement <- renderUI({
    if (is.null(input$workbook)) {
      return(span(style = "color:rgba(235,235,235,0.5);", "Upload a completed workbook to see the CRediT statement here."))
    }
    span(result()$statement)
  })
}

shinyApp(ui, server)
