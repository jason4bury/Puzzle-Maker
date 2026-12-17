<p align="center">
  <img src="assets/Puzzle-Maker.png" alt="Puzzle Maker icon" width="128">
</p>

# Puzzle Maker

Printable word searches, dingbats and anagrams, saved as Word sheets with answers.

![Version](https://img.shields.io/badge/version-v1.00-blue) ![Platform](https://img.shields.io/badge/platform-Windows-0078D6) ![PowerShell](https://img.shields.io/badge/PowerShell-5.1-5391FE) ![Licence](https://img.shields.io/badge/licence-MIT-green) ![Last commit](https://img.shields.io/github/last-commit/jason4bury/Puzzle-Maker)

## ✨ Features

Puzzle Maker is a PowerShell/WPF tool for making puzzles to print and hand out: for a quiz night, a classroom, a family Christmas or a rainy afternoon. Every puzzle comes with its answer sheet. Word isn't needed: the Word files are written by the app itself.

- **Word search**: your own words (one a line; spaces, hyphens and accents are fine) or one of 59 ready-made lists, A to Z (Christmas, Halloween, Bonfire Night, Animals, Birds, Football, Food, Cheeses, Countries, UK cities, 60s to 90s music, Doctor Who, Pantomime and many more). Grids from 8 x 8 to 20 x 20, and three levels: **Easy** (across and down), **Medium** (and backwards) and **Hard** (every way, diagonals too). Words that are too long or won't fit are listed, never silently dropped. **Shuffle again** lays the same words out a new way. The answers ring every word in highlighter colours.
- **Dingbats**: a bank of 144 word pictures, 12 of them for Christmas (HEAD over HEELS, JINSIDEOB, FIRE written backwards...), with a search box. Pick the ones you want, or **Random 12** for a ready-made set, and put them in order. **Make your own** from 15 layouts: just the words, stacked, over a line, backwards, repeated, big and small, inside another word, upside down, diagonal, going up, going down, spaced out, crossed out, in a box and in a mirror, with a live preview. **Keep in my bank** saves yours for next time.
- **Anagrams**: your answers, each with an optional hint (`Paris: capital of France`), or one of 37 ready-made lists (capital cities, football clubs, TV soaps, British sitcoms, classic films, Doctor Who, nursery rhymes, kings and queens and more), most with hints. **Scramble** never gives back the answer itself. Keep multi-word answers in words or run the letters together, and show how many letters, like (3, 5).
- **The page as it prints**: the right-hand side shows the sheet exactly as it will come out, with a **Puzzle / Answers** switch.
- **Print** the puzzle, the answers or both, on any printer (Ctrl+P).
- **Save to Word**: two `.docx` files, `<title>.docx` and `<title> - Answers.docx`, in a folder named after the puzzle inside the folder you choose. Nothing is chosen for you: it asks the first time.
- **My puzzles**: **Save** (Ctrl+S) keeps a puzzle to open and change later; search, open and delete (to the Recycle Bin).
- A4 or US Letter paper, **light, dark or the same as Windows**, slim scroll bars, Clear buttons in every box, Help (F1) and About. It remembers the window's size and place.

## 🖼️ Screenshots

![A word search](docs/screenshots/word-search.png)

![Its answers, in the dark look](docs/screenshots/word-search-answers-dark.png)

![Dingbats](docs/screenshots/dingbats.png)

![Anagrams](docs/screenshots/anagrams.png)

*The puzzles in the screenshots are sample content.*

## 📋 Requirements

- Windows 10 or 11.
- Windows PowerShell 5.1 (built into Windows) with .NET Framework 4.7.2 or later.
- A printer for printing. Word (or any program that opens `.docx`) only to open the saved sheets.

## 📦 Installation

1. Download `Puzzle-Maker-v1.00.zip` from the [latest release](../../releases/latest) and unzip it wherever you like to keep it.
2. Double-click **Puzzle Maker.cmd** in the unzipped folder. It makes a **Puzzle Maker** shortcut there and in the Start menu, and starts the tool. From then on, use the shortcut, the Start menu or a pinned taskbar button.

Nothing is installed and no Windows settings are changed. The shortcut runs the script with PowerShell's execution policy bypassed for that run only.

**From the repo:** clone it and double-click **Start Puzzle Maker.cmd**.

### Why no exe

Home tools used to ship as PS2EXE exes, and antivirus programs (ESET among them) kept flagging those exes as generic trojans by mistake. A plain script and a shortcut give the same one-click start without the false alarms, and you can read exactly what runs.

### Build a release

Double-click **Build.cmd** in the repo folder. It reads `build.json`, checks every script for syntax errors and that `$script:AppVersion` matches the newest `CHANGELOG.md` entry, runs PSScriptAnalyzer if it's installed, copies the release files into `..\Builds\Puzzle Maker v<version>\`, zips that folder for the GitHub release, refreshes `..\Builds\Puzzle Maker.lnk` (what the Home Launcher starts) and scans the result with ESET's command-line scanner if it's installed.

`tools\Make-Icon.ps1` draws the icon in the app's colour (read from `$script:AccentColour` in the main script); it isn't part of the release.

## 🚀 Usage

1. Start Puzzle Maker and pick a tab.
2. **Word search**: type a title and your words (or pick a list and press **Load**), choose the grid size and how hard, and press **Make it**.
3. **Dingbats**: double-click dingbats in the bank (or press **Random 12**), or make your own at the bottom.
4. **Anagrams**: type the answers, a hint after a colon if you like, and press **Scramble**.
5. Check the page on the right (switch to **Answers** to see those), then press **Print...** or **Save to Word**. **Save** keeps it in **My puzzles**.

## ⚙️ Configuration

**Settings** has the folder for Word sheets (blank until you choose one), the paper size (A4 or US Letter) and the look (Light, Dark or the same as Windows, used from the next start). Settings stays open after Save.

**Where settings live:** everything is in `%APPDATA%\Puzzle Maker\`: `settings.json`, your saved puzzles (`puzzles\`, one JSON file each), the dingbats you kept (`my-dingbats.json`) and a log. It stays on your PC and is never inside the repo or the `Builds\` folder, so rebuilding or updating can't touch it. Nothing is sent anywhere.

## 📝 Changelog

See [CHANGELOG.md](CHANGELOG.md).

## 📄 Licence

[MIT](LICENSE). Copyright (c) 2026 Jason Rhodes.

Word is a trademark of Microsoft. It isn't part of this tool.

Created by Jason Rhodes, built with Claude (Anthropic).
