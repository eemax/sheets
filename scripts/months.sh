#!/bin/sh
# Makes internal/engine/months.txt: what a month's name may begin with, in every language
# Unicode's CLDR (as Babel has it) and this Mac know. Needs a Mac with swift, and uv.
#
#   scripts/months.sh > internal/engine/months.txt
set -e
work=$(mktemp -d)
trap 'rm -r "$work"' EXIT
cat > "$work/months.swift" <<'SWIFT'
import Foundation
var out = Set<String>()
func add(_ locale: Locale, _ calendar: Calendar.Identifier) {
  let f = DateFormatter()
  f.locale = locale
  f.calendar = Calendar(identifier: calendar)
  for names in [f.monthSymbols, f.shortMonthSymbols, f.standaloneMonthSymbols, f.shortStandaloneMonthSymbols] {
    for name in names ?? [] { out.insert(name) }
  }
}
for id in Locale.availableIdentifiers {
  let locale = Locale(identifier: id)
  add(locale, .gregorian)
  let language = String(id.prefix(while: { $0 != "_" && $0 != "-" }))
  // Where another calendar is the one people write.
  if ["ar", "ur", "ps", "ckb", "sd", "ug", "fa"].contains(language) {
    for c in [Calendar.Identifier.islamicUmmAlQura, .islamic, .persian] { add(locale, c) }
  }
  if language == "he" { add(locale, .hebrew) }
}
print("macOS \(ProcessInfo.processInfo.operatingSystemVersion.majorVersion)")
for name in out { print(name) }
SWIFT
swift "$work/months.swift" > "$work/mac.txt"
cat > "$work/months.py" <<'PY'
import re, sys, unicodedata
import babel, babel.core
from babel.localedata import locale_identifiers

mac, *names = open(sys.argv[1], encoding="utf-8").read().splitlines()
names = set(names) | {"Mrz"}  # Windows writes the German March so
for i in locale_identifiers():
    for by_width in babel.Locale.parse(i).months.values():
        for width in ("wide", "abbreviated"):
            names |= {str(n) for n in by_width.get(width, {}).values()}

def plain(s):  # as plainLetters has it (internal/engine/months.go)
    s = unicodedata.normalize("NFD", s.lower())
    return "".join(c for c in s if not unicodedata.category(c).startswith("M")).replace("ı", "i")

words = set()
for name in names:
    found = re.findall(r"[^\W\d_]+", plain(name))
    if len(found) == 1 and len(found[0]) >= 3:
        words.add(found[0])
words = sorted(words)
print(f"# The beginnings a month's name may have: the names, long and short, of the languages in Unicode's CLDR {babel.core.get_cldr_version()} and in {mac},")
print("# in small letters without accents, but for those another begins with. Made by scripts/months.sh.")
for word, following in zip(words, words[1:] + [""]):
    if not following.startswith(word):
        print(word)
PY
uv run -q --with babel python "$work/months.py" "$work/mac.txt"
