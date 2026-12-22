# 22 cost plan: how the prompt can be read, and what the grader accepts

Each line of the prompt, the readings a sensible person could have, and how `check.py` takes them.

| Prompt | Readings | Accepted, and how |
|---|---|---|
| 1. Fire alarm at the end of Services | One: a line under 3.4, above the subtotal. | It must be the section's last line. A ref typed as a number sorts and aligns apart from the others: that costs the item on how new lines look, once, not each line's own. |
| 2. Three invoices, none paid | Entered under the name the prompt gives (Holm Bygg) or the new one (point 6). | Either in this item; the old name left anywhere fails only the rename. Paid must say No: that is how the file marks unpaid. Case is free. The dates must be dates: text that looks like one fails here. An item ref typed as a number still sums, and costs the item on how the new invoices look, once. |
| 3. HB-112 has been paid | One: Yes in Paid. | Any case. |
| 4. Ceilings to 2.4, "their invoices with them" | The invoices' Item ref becomes 2.4; or their rows are also moved somewhere. | Ref 2.4; the order is point 11's. The line keeps its figures, supplier and note. The note may sit on any cell of its line. |
| 5. Delete the bike shed's line | The row goes; or its cells are emptied. | Only the row gone: "delete its line", and a gap in the section is not that. The other refs stay. Its supplier has other work and stays. |
| 6. The new name everywhere | All cells, the note, Overview's subtitle; perhaps invoice numbers (HB-) too. | Cells and note. The numbers are the supplier's own and must stay. |
| 7. Contingency 10% | One: the rate in its cell. | A value or a formula giving 10%, followed by both contingency amounts and the totals. |
| 8. Section 5 | Heading, two lines, subtotal, as the other sections; the subtotal's wording. | The heading's name is the prompt's. The subtotal's label must hold "subtotal" and "External works". |
| 8. "nothing committed yet" | Blank (as 3.2 and 4.3 are) or 0. | Both. |
| 8. New suppliers' trade | "Paving", "Paving works", "Landscaping", "Landscaper". | Anything with "pav" and "landscap". Any place in the table. |
| 8. No contact yet | Blank, a dash, "TBC", "none yet". | All of these; a name fails. |
| 9. On Overview after Finishes | A row in the table, right under Finishes, counted in its total; a pair of columns in the chart. | "External works" or "5 External works". The figures may be read from Costs in any way. The chart may be changed or made anew, anywhere on Overview, reading Overview or Costs, with its title kept. |
| 10. Left to invoice | On each line, committed less invoiced; subtotals and totals by sum or by difference. Where nothing is committed: 0, blank, or minus what is invoiced. Zeros as 0 or as a dash. | All of these. The number format may be Invoiced's or Variance's, the columns on both sides having one of the two. The Contingency row is open: not graded. |
| 11. Sort by date | One. No two dates are equal after the edits. | Rows stay whole, and the note on FH-77 stays with it. |

Not said, but part of doing it: new rows look, colour, check and group like their neighbours; the ranges that ended at the last section (Ordered on
Suppliers, Items over budget on Overview, the supplier list, the print area) reach the new one; names, tables, panes and widths stay. The supplier
list may be a name, a range or longer than the data. The invoice table's filter must reach its last row, or be off. The overspend colour covers the
totals, as it did. A check on entry counts only when it raises its alert. The print area may be removed. Widths may differ by 1, the new column's may be larger.

## The final questions

**The new total forecast including contingency: 763,290.** Forecast is a column of the file (committed when there is any, otherwise budget), and
its total row says "Total including contingency", so there is one figure: 693,900 plus 10%. Rounded to the hundred or thousand (763k, 763,300)
passes, as do 763 290 and 763.290. The right figure fails only when the reply calls it the budget and calls another one the forecast. The figure before contingency, or with 8% (749,412), alone fails. All accepted readings above give the same total.

**The items over budget: 1.2 Drainage, 2.3 Windows, 2.4 Acoustic ceilings.** By ref or by name; the ceilings by name or as 2.4 ("was 4.4" may be
added). "Items" are the lines: naming sections that are over as well is neither needed nor held against it. The bike shed was over and is
cancelled: said to be over now, it is wrong; "was over, now cancelled" is fine. 2.2 is exactly on budget and is not over. An item counts as named
when it stands in a clause, or a list under a sentence or heading, that says over, above, exceeds or overspent. A neutral lead-in may stand between
the heading and the list, or "these are over budget" may follow the list. One said to be within or under budget does not count; "now under
Structure" says where a line is, not that.
