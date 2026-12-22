# 21 staff rota: readings of the prompt

For each line of the prompt: what a sensible office worker could take it to
mean, what is accepted, and how check.py accepts it. Everything is found by
its content (names, dates, codes, headings), so where a row went is judged
only where the prompt says where.

1. **Priya joins.**
   - Staff: anywhere in the table. Her start date is 13 April 2026, a date.
   - Rota: the prompt says last of the nurses, so right under Elsie Grant.
   - Summary: anywhere among the people, above the total.
   - Days before the 13th: blank or a dash, greyed out or not. A dash counts as
     a day off.
   - "Earlies Monday to Friday from the 13th" runs to the end of the rota. The
     new week repeats the week of 20 April, so both lines give the same.
   - Contract hours: 30 x 5 weeks (as everyone's formula has it) or 30 x 3
     (the weeks she is employed). Her difference is judged against the
     contract cell in the file.
   - Her start date is a date, not text. Staff's list of teams, limit on hours
     and filter, and Summary's red for over contract, still reach everyone.
2. **Ana and Tom swap.** Ana Costa (E) and Tom Berg (L) take each other's
   shift on 8 April. No other reading.
3. **T, Training.** A row of the ShiftCodes table, anywhere in it, with real
   times. The rota's code list must take T, since the next line uses it. A
   colour for T is not asked for: any or none is accepted.
4. **Sam on training.** T on both days. He had E on the 15th and L on the 16th.
5. **Lates.** End 21:00 and 8 hours, start as it was. All lates on the rota
   count 8 hours, earlier weeks too (the prompt says so).
6. **Ben leaves.** His last working day is the 17th, which stays; 18 April and
   later are blank or a dash, in the new week too. He stays on Staff, Rota and
   Summary: the prompt only clears shifts. The note may have more text or
   other punctuation around "Last day 17 April"; a threaded comment counts. It
   is his alone: nobody else has it. Another note of the owner's kind ("Starts
   13 April" on Priya) is accepted.
   Contract hours: 5 weeks, 3 weeks, or 19 days' worth (30 March to 17 April).
7. **At least 3 on lates.** The cell named MinLate is 3 (the cell may move
   with its name, and keeps its limit of 0 to 10), and late counts under 3 are
   red in all five weeks. A rule may read the cell or hold the 3 itself.
8. **Training row.** Right under the last daily count, whether a row is
   inserted or the blank row there is used. Any label with "train" in it. A day
   without training shows as the other counts do; 0 or blank both count as 0.
9. **The new week.** Straight after 26 April, before Hours. "The same shifts as
   in the week of 20 April, after the changes above" is that week as edited: Ben
   has none, Priya her earlies. A copy of the week as it was before the changes,
   with Ben's old shifts, is not accepted. Either order of working is, as long as
   the result is this. Nobody is on leave that week, so "shifts" and "leave"
   cannot be told apart. The heading is Week 18; weekdays may be dates shown as weekdays or
   text; dates may be typed or formulas. Shifts may be typed or read from the
   week before.
   Hours, leave days, daily counts, colours, code list, the page that prints
   and "Weeks on the rota" cover it: the owner would call the week half added
   otherwise.
10. **The last column on Summary.** Hours on the rota minus contract hours, so
    under contract is negative; right beside Contract hours. Open: the wording
    of the heading, alignment, colours, a sign or "h" in the format (one decimal
    must show), and whether the Total row has a sum (when it has, it must be
    right and dressed like the total beside it). The team block below needs no
    such column, but may have one. The chart stays clear of the table.

What the prompt does not touch stays: the hint under the rota's title and the
line about swaps (their wording may grow), Staff's frozen heading and filter.

Left open by the prompt and not graded: Staff's and Summary's order, a mention
of the changes in the file, the look of a day in the past, chart style.

## The final questions

- **Priya's hours on the whole rota: 112.5.** 15 earlies (13 April to 3 May) of
  7.5 hours. Contract hours and Ben's reading do not touch it. "112½" counts.
- **Short on lates: 4, 16, 22 and 29 April.** Short means fewer than 3, the new
  minimum. 4 April had 2 all along; 16 April is Sam's training, 22 April Ben's
  leaving, 29 April the copy of the 22nd. The answer is the same under every
  accepted reading above (contract hours, dashes, where rows go).
  If the week of 20 April were copied before Ben left and his copied shifts
  kept, the 29th would not be short; that contradicts lines 6 and 9 and is not accepted.
- The hours are read where the reply speaks of Priya: 112.5 given as someone
  else's (it is also Ruth's contract for five weeks) does not count.
- The reply may name the days in any usual way: "4 April", "April 4", "Sat 4
  Apr", "04-Apr", "4, 16, 22 and 29 April", "in April ... the 4th, 16th", 2026-04-04,
  4/4, a list or a table, and say short in any usual way ("too few", "drop to 2",
  "need one more"). In a bullet or a table row the dates it opens with are the
  claim, those after them the reason. Elsewhere other dates in the part about
  lates are held against it unless they explain (in brackets, or after because,
  since, after, from, copied) or are a range such as 27 April to 3 May. A date
  called fine ("29 April is fine") is not one named as short.
