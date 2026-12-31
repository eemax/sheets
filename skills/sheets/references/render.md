# Looking at a sheet: render

    sheets render book.xlsx Sales                 # writes book-Sales.png next to the file
    sheets render book.xlsx 'Sales!A1:H30' -o check.png
    sheets render book.xlsx Sales -o page.html    # an HTML page for people

- Check the picture and `not_drawn` for omissions such as sparklines
  or rich text. Fonts approximate Excel. Unknowns show as `?`.
  To update, use `-o check.png --replace`.
