# New versions: what is asked, and how a release is made

## What an installed sheets does

- **When:** at most once a day (UTC), beside a command. A process of its own
  does it: no command waits for it, and it ends within 15 seconds whatever happens.
  A command of 50 ms is over long before the answer is there. The answer is kept,
  and a later command reads it from the disk. The command itself writes nothing for it:
  to start the process takes some 2 ms, and a file, on a Mac, could take 20 and more.
- **What is asked:** one plain read of
  `https://github.com/eemax/sheets/releases/latest/download/latest.txt`. No account, no
  identifier, no version, nothing about a person, a machine or a workbook. The
  request names the program (`User-Agent: sheets`). GitHub sees the network address,
  as with any request.
- **What is taken from it:** a version, a date, and one of two kinds. Anything not
  written exactly so, larger than 100 bytes, or led to another host is ignored in
  silence. All words shown are built into the program, since agents read them.
- **What is said:** one line on stderr after a command that succeeded, at most one a
  day for all of a person's commands on a machine. An ordinary version is told again
  after a week, one that mends a fault that could damage files the next day.
- **Who neither looks nor tells:** what was built from a checkout or a branch, and a
  copy inside an app. `script` prints no line, since its output is the script's.
- **Off:** `SHEETS_UPDATE=off`, or for good `sheets update --off` (a file `sheets/update-off`
  in the user's configuration folder). Off by itself where `CI` is set, and on Azure
  Pipelines, Jenkins, TeamCity and CodeBuild.
- **What is kept:** the folder `update` in the cache: the answer, and a mark for each
  day there was a look or a line, for a week. Where it cannot be written there is
  neither.

An installed skill that is older than the program is told in the same line's place,
without the network, and only by a release. `sheets skill --install` writes the version
and a checksum into its frontmatter. The skills from before it did are known by their
checksum alone.

## `sheets update`

`--check` says what there is and the command. Without it, sheets updates itself where
it can:

| How it was installed | What `sheets update` does |
| --- | --- |
| `go install …@v0.1.2` | has Go build the new version beside it, then puts it in its place |
| a program of a release | fetches the new one and compares it with the release's `SHA256SUMS` |
| built from a checkout, or on Windows | prints the command, changes nothing |
| inside an app, or in a package manager's folder | says so, changes nothing |

The new program is made in a folder beside the old one and has to answer its version
there. The two then trade names at once, and it has to answer again from there, or
the old one goes back. So there is a whole program at every moment, also when the
update is killed or the disk is full. If the disk refuses even to let the old one back, it
is kept, and the message says where.

**What an update may touch.** Only what it can tell to be its own, asked again right
before it is changed:

- **Files beside the program.** The folder an update works in holds a file that says
  which program it is for. The next update of that program clears up what a killed one
  left: folders that say so, and in them the files an update makes. Anything else
  stays, whatever its name.
- **The program.** One update at a time has it. It is replaced only if it is the file
  that was there before the network was asked and answers with the version that runs, and
  taken back only if what stands there is what the update put. What another puts there
  meanwhile stays, or goes back where it came in that very moment (on a disk where two files
  cannot trade names, such a file is lost).
- **The skill.** It follows if it is of an older version and nobody edited it. The new
  program checks that when it writes, file by file, so an edit made meanwhile stays. A
  newer skill stays too. One that does not say its version and is not known stays, and
  `sheets update` gives the command that replaces it. `SKILL.md` is written last. An
  install that was ended in between is told from an edit by what it noted
  beside the files (`.installing`), and the next `sheets update` finishes it, also when
  the program itself is up to date. That note is known by its first words and its own
  checksum: any other file of that name stays and counts for nothing.
- **Files of yours in the skill's folder.** They stay. Where the new skill has a reference of
  the same name that the old one had not, the whole skill is left as it is, and
  `sheets update` says which file it is.

**What the checksum proves.** That the file arrived whole, and is the one the release
names. `SHA256SUMS` comes from the same place as the program, so it does not prove who made
it: someone who can change the release can change both. What vouches for that is the
connection to GitHub and the account that publishes there. A copy installed with Go stands on
more: Go compares the source with its public checksum database, which shows if a
version was ever changed after it was first seen.

## Making a release

Every release needs `latest.txt`. Without it no installed copy hears of the release.

1. Decide the kind. `damage` is for a release that mends something that could damage or
   lose what is in a file. Everything else is `ordinary`.
2. Get the file of the release before: it may name an older one that mended damage,
   which has to stay known to those who skipped it. The first release to carry the
   file takes `--previous none`.
3. Tag the commit with exactly the version (`v0.1.2`), and check that commit out with no
   change of its own. Go builds the module from the tag, and the script builds from
   the checkout: both have to be the same source. The script refuses anything else.
4. Make the files. The script publishes nothing:

   ```bash
   go run ./scripts/release --version v0.1.2 --kind ordinary --previous before/latest.txt --out dist
   ```

   With `--build darwin/arm64,linux/amd64` it also makes the programs, as
   `sheets-v0.1.2-darwin-arm64.gz`, and `SHA256SUMS`. Such a program knows it came from a
   release, and updates from the next one's.
5. Publish the release of that tag as a draft, with every file in `dist` attached, and only then make it
   the latest. A draft or a prerelease is not seen.

The file has one line, or two:

```
v0.1.2 2027-01-05 ordinary
v0.1.1 2027-01-03 damage
```

The first line is the release itself. The second stands there only where the first is
ordinary: the newest release before it that mended damage.
