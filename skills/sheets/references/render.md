# Looking at a sheet: render

    sheets render book.xlsx Sales                 # writes book-Sales.png next to the file
    sheets render book.xlsx 'Sales!A1:H30' -o check.png
    sheets render book.xlsx Sales -o page.html    # an HTML page for people

- Look at the picture before handing over the file. Update it with
  `-o check.png --replace`. Unknowns show as `?`.
- Fonts approximate Excel. Charts and banding show, other conditional
  formats and table styles don't. See `cond --list` and `style --show`.
