Problem: creating credit statements for manuscripts especially with large author lists is a huge pain. 

There are credit builders that require the lead (or a single author) to select the credit roles for everyone. 

But it would be easier if everyone can just input their own roles and that can be processed into the right text format. 

## Excel Sheet

We're going to create an excel sheet with columns for authors and rows for credit categories. 

There will be three tabs. 

Tab 1 will have basic instructions in 1 large cell

Tab 2 is just yes / no (default to no) for each category. 

Tab 3 wll have lead, equal, supporting, and "none" as options (defualt to none)

dont accept other options. 

The spreadsheet should use coloring to help with usability. 

The first column is the name of the category with a hyperlink to the detailed page on the credit website (e.g., https://casrai.org/credit/roles/conceptualization)

The second column is a description of the category verbatim from the credit site. 

The Remaining 8 columns should have "Author 1", "Author 2", ... etc. up to 8 authors in the template

The top row and the leftmost 2 columns should be frozen to help with scrolling. 

There is some information in another md file called credit-website.md. 

## R script

A single file .R script with a function that takes in this file and turns it into a nicely formatted output text in this format: 

Zhang San: Conceptualization (lead), Methodology, Writing — original draft. Priya Patel: Data curation (lead), Investigation, Writing — review & editing. Erin Wright: Visualization, Investigation. Adam Lloyd: Supervision, Software (lead), Validation. Maria García-López: Writing — review & editing, Funding acquisition.

where the roles in parenthesis are omitted if the yes/no tab is the one selected. This is an example from the credit website. 

## Shiny app

A very simple shiny app from a single app.R file with minimal dependencies that will take the file as an upload and produce the credit statement to be copied and
pasted into a journal article. I will use webR to wrap it in web assembly and host it on my website. You should be able to download
the excel sheet template from the shiny app. 

