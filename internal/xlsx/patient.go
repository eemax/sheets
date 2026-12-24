package xlsx

import "time"

// What sheets works out has limits of time, by the clock: results as a file is
// saved, Excel's compared with the calculator's, the colours of rules. On a
// machine with too much to do a small workbook can run into one, and says so, as
// it should. A test that compares answers would then be about the machine.

// patience is by how much those limits are stretched.
var patience time.Duration = 1

// Patient stretches the limits for a test program that compares answers, to where
// they only stop what never ends. It is called before anything else is.
func Patient() { patience = 100 }
