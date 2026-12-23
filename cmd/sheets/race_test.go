//go:build race

package main

// raceMore is how much more time and memory a command may take under the race
// detector, which keeps a record of every address beside it.
const raceMore = 3
