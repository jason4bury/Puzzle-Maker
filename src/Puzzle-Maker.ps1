<#
.SYNOPSIS
    Puzzle Maker - Printable word searches, dingbats and anagrams, saved as Word sheets with answers.

.DESCRIPTION
    PowerShell/WPF tool for making printable word searches, dingbats and anagrams with answer sheets.

    Word search: your own words or a ready-made list, a grid from 8 x 8 to 20 x 20, Easy (across and
    down), Medium (and backwards) or Hard (and diagonally). Dingbats: a bank of word pictures (HEAD over
    HEELS and the like) to pick from, or make your own from 15 layouts. Anagrams: your answers, with
    optional hints, scrambled so none comes out as itself. Every puzzle prints, saves as two Word files
    (the puzzle and its answers, in a folder of its own) and keeps in My puzzles to open again.

    Project layout (house style):
        <project>\Source\               the git repo (this script is in Source\src\)
        <project>\Source\assets\        icon (.ico) and logo (.png)
        <project>\Builds\               "Puzzle Maker v<version>\" release folders, their zips and
                                        "Puzzle Maker.lnk", made by Build.cmd (no exe)
    Settings and data: %APPDATA%\Puzzle Maker

.NOTES
    Author:    Jason Rhodes
    Copyright: (c) 2026 Jason Rhodes - MIT licence (see LICENSE)
    Version:   see $script:AppVersion below and CHANGELOG.md
    Runs in Windows PowerShell 5.1 on an STA thread (WPF needs it).
    Test hooks: PZM_DATA_DIR (data folder), PZM_TEST_HOOK (a script run once the window is up),
    PZM_LOOK (Light or Dark, for screenshots).
#>

#Requires -Version 5.1

$ErrorActionPreference = 'Stop'

# The version lives here and in CHANGELOG.md; Build.cmd stops if they disagree.
# Two-digit minor: 1.00, 1.01 ... 1.10. The release folder is "Puzzle Maker v<version>".
$script:AppName     = 'Puzzle Maker'
$script:AppVersion  = '1.03'
$script:Description = 'PowerShell/WPF tool for making printable word searches, dingbats and anagrams with answer sheets'
$script:Copyright   = 'Copyright (c) 2026 Jason Rhodes'
$script:RepoUrl     = 'https://github.com/jason4bury/Puzzle-Maker'
$script:IsPrivate   = $false   # private tools keep their data in <project>\Data, inside the vault
$script:AppId       = 'jason4bury.Puzzle-Maker'   # taskbar ID; the shortcut made by New-PuzzleMakerShortcut.ps1 uses the same one

# The app's one colour. Change it here only: the light and dark shades, the sheets' titles and
# tools\Make-Icon.ps1 (which reads it from this line) all follow it.
$script:AccentColour = '#2F5C8F'   # Denim, picked by Jason 2026-12-16

# ---------------------------------------------------------------------------
#  Where is everything? No exe: this script runs from Source\src\ (while
#  developing) or from a release folder, Builds\Puzzle Maker v<version>\ (or
#  wherever the release zip was unpacked), with assets\ beside it.
# ---------------------------------------------------------------------------
# WPF needs an STA thread. Started any other way, restart in Windows PowerShell with -STA.
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    Start-Process -FilePath $ps -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', "`"$PSCommandPath`"")
    return
}

# One taskbar button with the tool's own icon (not PowerShell's), and pinning it pins the tool.
try {
    Add-Type -Namespace 'HomeTool' -Name 'Shell' -MemberDefinition '[DllImport("shell32.dll", CharSet = CharSet.Unicode)] public static extern int SetCurrentProcessExplicitAppUserModelID(string appId);'
    [void][HomeTool.Shell]::SetCurrentProcessExplicitAppUserModelID($script:AppId)
} catch { Write-Verbose "No taskbar ID: $($_.Exception.Message)" }

$script:ProgramDir = Split-Path -Parent $PSCommandPath
$script:AssetsDir  = @((Join-Path $script:ProgramDir 'assets'), (Join-Path (Split-Path -Parent $script:ProgramDir) 'assets')) |
    Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
if (-not $script:AssetsDir) { $script:AssetsDir = Join-Path $script:ProgramDir 'assets' }

function Get-DataDir {
    <# Public tools: %APPDATA%\<App Name>. Never inside Source\ (keeps personal data out of git) or a
       release folder (each version has its own, so data kept there would be left behind by the next
       version). PZM_DATA_DIR overrides it (for tests). #>
    if ($env:PZM_DATA_DIR) { return $env:PZM_DATA_DIR }
    if (-not $script:IsPrivate) { return (Join-Path $env:APPDATA $script:AppName) }
    $up = Split-Path -Parent $script:ProgramDir
    if (@('Source', 'Builds') -contains (Split-Path -Leaf $up)) { return (Join-Path (Split-Path -Parent $up) 'Data') }
    return (Join-Path $script:ProgramDir 'Data')
}
$script:DataDir      = Get-DataDir
$script:SettingsPath = Join-Path $script:DataDir 'settings.json'
$script:LogPath      = Join-Path $script:DataDir "$($script:AppName).log"
$script:PuzzleDir    = Join-Path $script:DataDir 'puzzles'
$script:MyBankPath   = Join-Path $script:DataDir 'my-dingbats.json'
foreach ($d in $script:DataDir, $script:PuzzleDir) { if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null } }

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml, Microsoft.VisualBasic, ReachFramework, System.Printing

# Folder picker: when this tool needs the user to choose a folder, use
#   $dlg = New-Object HomeTools.FolderDialog; $dlg.Description = '...'; if ($dlg.ShowDialog() -eq 'OK') { $dlg.SelectedPath }
# (Windows' own Explorer-style box), never System.Windows.Forms.FolderBrowserDialog.
# ---------------------------------------------------------------------------
#  Home Tools folder picker (shared helper, v1.00)
#
#  Windows' own Explorer-style "Select Folder" box (IFileOpenDialog with
#  FOS_PICKFOLDERS) in place of the old "Browse For Folder" tree.
#
#  HomeTools.FolderDialog has the same members as
#  System.Windows.Forms.FolderBrowserDialog, so a tool swaps
#      New-Object System.Windows.Forms.FolderBrowserDialog
#  for
#      New-Object HomeTools.FolderDialog
#  and keeps the rest of its code (Description, SelectedPath, ShowDialog,
#  Dispose, the "-eq 'OK'" checks).
#
#  - Description becomes the box's title; SelectedPath is where it opens
#    (or the nearest folder above it that still exists).
#  - ShowDialog() / ShowDialog($owner): $owner can be a WinForms form, a WPF
#    window, a window handle or nothing (then the active window owns it).
#  - Returns [System.Windows.Forms.DialogResult] OK / Cancel when WinForms is
#    loaded, or the text 'OK' / 'Cancel' when it isn't (compares the same).
#  - No generic collections, so it compiles in Windows PowerShell 5.1 and
#    PowerShell 7 alike.
#
#  Canonical copy: E:\Created\_shared\Folder-Picker\Folder-Picker.ps1.
#  Tools are single-file builds, so each tool carries its own copy of this block.
# ---------------------------------------------------------------------------
if (-not ('HomeTools.FolderDialog' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
namespace HomeTools {
    [ComImport, Guid("DC1C5A9C-E88A-4dde-A5A1-60F82A20AEF7")] internal class FileOpenDialogCom { }
    [ComImport, Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IShellItem {
        void BindToHandler(IntPtr pbc, ref Guid bhid, ref Guid riid, out IntPtr ppv);
        void GetParent(out IShellItem ppsi);
        void GetDisplayName(uint sigdnName, [MarshalAs(UnmanagedType.LPWStr)] out string ppszName);
        void GetAttributes(uint sfgaoMask, out uint psfgaoAttribs);
        void Compare(IShellItem psi, uint hint, out int piOrder);
    }
    [ComImport, Guid("42f85136-db7e-439c-85f1-e4075d135fc8"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IFileOpenDialog {
        [PreserveSig] int Show(IntPtr parent);
        void SetFileTypes(uint cFileTypes, IntPtr rgFilterSpec);
        void SetFileTypeIndex(uint iFileType);
        void GetFileTypeIndex(out uint piFileType);
        void Advise(IntPtr pfde, out uint pdwCookie);
        void Unadvise(uint dwCookie);
        void SetOptions(uint fos);
        void GetOptions(out uint pfos);
        void SetDefaultFolder(IShellItem psi);
        void SetFolder(IShellItem psi);
        void GetFolder(out IShellItem ppsi);
        void GetCurrentSelection(out IShellItem ppsi);
        void SetFileName([MarshalAs(UnmanagedType.LPWStr)] string pszName);
        void GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string pszName);
        void SetTitle([MarshalAs(UnmanagedType.LPWStr)] string pszTitle);
        void SetOkButtonLabel([MarshalAs(UnmanagedType.LPWStr)] string pszText);
        void SetFileNameLabel([MarshalAs(UnmanagedType.LPWStr)] string pszLabel);
        void GetResult(out IShellItem ppsi);
    }
    public class FolderDialog : IDisposable {
        [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
        private static extern void SHCreateItemFromParsingName(string pszPath, IntPtr pbc, ref Guid riid, out IShellItem ppv);
        [DllImport("user32.dll")] private static extern IntPtr GetActiveWindow();

        public string Description = "";
        public string SelectedPath = "";
        public string InitialDirectory = "";
        public string OkButtonLabel = "";
        public bool ShowNewFolderButton = true;      // kept for FolderBrowserDialog code; the new box always has New folder
        public bool UseDescriptionForTitle = true;
        public bool AutoUpgradeEnabled = true;      // kept for FolderBrowserDialog code; always the new box
        public object RootFolder;                    // kept for FolderBrowserDialog code; not used
        public object Tag;

        public object ShowDialog() { return ShowDialog(null); }

        public object ShowDialog(object owner) {
            IFileOpenDialog dlg = (IFileOpenDialog)new FileOpenDialogCom();
            try {
                uint options;
                dlg.GetOptions(out options);
                dlg.SetOptions(options | 0x20 | 0x40 | 0x800);   // pick folders, file system only, must exist
                if (!string.IsNullOrEmpty(Description)) { dlg.SetTitle(Description.Replace("\r", " ").Replace("\n", " ")); }
                if (!string.IsNullOrEmpty(OkButtonLabel)) { dlg.SetOkButtonLabel(OkButtonLabel); }
                string start = NearestFolder(string.IsNullOrEmpty(SelectedPath) ? InitialDirectory : SelectedPath);
                if (start != null) {
                    try { Guid g = typeof(IShellItem).GUID; IShellItem item; SHCreateItemFromParsingName(start, IntPtr.Zero, ref g, out item); dlg.SetFolder(item); }
                    catch (Exception) { }
                }
                if (dlg.Show(OwnerHandle(owner)) != 0) { return Result("Cancel"); }
                IShellItem result;
                dlg.GetResult(out result);
                string path;
                result.GetDisplayName(0x80058000, out path);   // SIGDN_FILESYSPATH
                SelectedPath = path;
                return Result("OK");
            } finally { Marshal.ReleaseComObject(dlg); }
        }

        public void Reset() { Description = ""; SelectedPath = ""; InitialDirectory = ""; OkButtonLabel = ""; }
        public void Dispose() { }

        private static string NearestFolder(string path) {
            try {
                string p = string.IsNullOrEmpty(path) ? null : path.Trim().Trim('"');
                while (!string.IsNullOrEmpty(p)) {
                    if (Directory.Exists(p)) { return p; }
                    p = Path.GetDirectoryName(p);
                }
            } catch (Exception) { }
            return null;
        }

        private static IntPtr OwnerHandle(object owner) {
            try {
                if (owner is IntPtr) { return (IntPtr)owner; }
                if (owner != null) {
                    PropertyInfo h = owner.GetType().GetProperty("Handle");
                    if (h != null && h.PropertyType == typeof(IntPtr)) { return (IntPtr)h.GetValue(owner, null); }
                    Type helper = FindType("System.Windows.Interop.WindowInteropHelper");   // WPF window
                    if (helper != null) {
                        object w = Activator.CreateInstance(helper, new object[] { owner });
                        return (IntPtr)helper.GetProperty("Handle").GetValue(w, null);
                    }
                }
            } catch (Exception) { }
            return GetActiveWindow();
        }

        private static object Result(string name) {
            Type t = FindType("System.Windows.Forms.DialogResult");
            if (t != null) { return Enum.Parse(t, name); }
            return name;
        }

        private static Type FindType(string fullName) {
            foreach (Assembly a in AppDomain.CurrentDomain.GetAssemblies()) {
                Type t = a.GetType(fullName, false);
                if (t != null) { return t; }
            }
            return null;
        }
    }
}
'@
}

#region CORE
# ---------------------------------------------------------------------------
#  The puzzle makers and the Word writer, in C# for speed:
#  word search grids, anagram scrambles and .docx files (written directly, so Word isn't needed).
# ---------------------------------------------------------------------------
if (-not ('PuzzleMakerCore.Puzzles' -as [type])) {
    Add-Type -ReferencedAssemblies System.IO.Compression, System.Core -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;

namespace PuzzleMakerCore {

public class Placed {
    public string Word = "";      // the letters in the grid
    public string Display = "";   // the word as typed, for the list
    public int Row, Col, DR, DC;
}

public class WordSearchResult {
    public string[] Rows = new string[0];
    public List<Placed> Placed = new List<Placed>();
    public List<string> Skipped = new List<string>();     // too long, or no room left
    public List<string> Duplicates = new List<string>();
    public List<string> NoLetters = new List<string>();
}

public static class Puzzles {
    /// <summary>Capital letters A to Z only: accents taken off, spaces and anything else left out.</summary>
    public static string LettersOnly(string s) {
        string n = (s ?? "").Normalize(NormalizationForm.FormD);
        StringBuilder b = new StringBuilder(n.Length);
        foreach (char c in n) {
            if (CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.NonSpacingMark) continue;
            char u = char.ToUpperInvariant(c);
            if (u >= 'A' && u <= 'Z') b.Append(u);
        }
        return b.ToString();
    }

    static readonly int[][] Across = { new[] { 0, 1 }, new[] { 1, 0 } };
    static readonly int[][] Backwards = { new[] { 0, 1 }, new[] { 1, 0 }, new[] { 0, -1 }, new[] { -1, 0 } };
    static readonly int[][] AnyWay = { new[] { 0, 1 }, new[] { 1, 0 }, new[] { 0, -1 }, new[] { -1, 0 },
                                       new[] { 1, 1 }, new[] { 1, -1 }, new[] { -1, 1 }, new[] { -1, -1 } };

    /// <summary>level 0 Easy (across, down), 1 Medium (and backwards), 2 Hard (and diagonally).</summary>
    public static WordSearchResult MakeWordSearch(string[] words, int size, int level, int seed) {
        Random rnd = new Random(seed);
        int[][] dirs = level <= 0 ? Across : (level == 1 ? Backwards : AnyWay);
        char[,] g = new char[size, size];
        WordSearchResult res = new WordSearchResult();
        HashSet<string> seen = new HashSet<string>();
        List<KeyValuePair<string, string>> list = new List<KeyValuePair<string, string>>();
        foreach (string w in words ?? new string[0]) {
            string d = (w ?? "").Trim();
            if (d.Length == 0) continue;
            string l = LettersOnly(d);
            if (l.Length < 2) { res.NoLetters.Add(d); continue; }
            if (!seen.Add(l)) { res.Duplicates.Add(d); continue; }
            list.Add(new KeyValuePair<string, string>(l, d));
        }
        // Longest first (they're the hardest to fit); words of the same length in a random order.
        var order = list.Select(p => new { P = p, K = rnd.Next() }).OrderByDescending(x => x.P.Key.Length).ThenBy(x => x.K).Select(x => x.P).ToList();
        foreach (var p in order) {
            Placed pl = p.Key.Length > size ? null : TryPlace(g, p.Key, size, dirs, rnd, level);
            if (pl == null) { res.Skipped.Add(p.Value); continue; }
            pl.Display = p.Value;
            res.Placed.Add(pl);
        }
        // Fill the gaps: mostly any letter, some from the words themselves so they don't stand out.
        string pool = string.Concat(res.Placed.Select(x => x.Word));
        for (int r = 0; r < size; r++)
            for (int c = 0; c < size; c++)
                if (g[r, c] == '\0')
                    g[r, c] = (pool.Length > 0 && rnd.NextDouble() < 0.35) ? pool[rnd.Next(pool.Length)] : (char)('A' + rnd.Next(26));
        res.Rows = new string[size];
        for (int r = 0; r < size; r++) {
            char[] row = new char[size];
            for (int c = 0; c < size; c++) row[c] = g[r, c];
            res.Rows[r] = new string(row);
        }
        res.Placed = res.Placed.OrderBy(x => x.Display, StringComparer.OrdinalIgnoreCase).ToList();
        return res;
    }

    static Placed TryPlace(char[,] g, string w, int size, int[][] dirs, Random rnd, int level) {
        List<int[]> spots = new List<int[]>();
        for (int d = 0; d < dirs.Length; d++) {
            int dr = dirs[d][0], dc = dirs[d][1];
            for (int r = 0; r < size; r++)
                for (int c = 0; c < size; c++) {
                    int er = r + dr * (w.Length - 1), ec = c + dc * (w.Length - 1);
                    if (er < 0 || er >= size || ec < 0 || ec >= size) continue;
                    spots.Add(new[] { r, c, dr, dc });
                }
        }
        // Shuffle, so every direction and place gets a fair chance.
        for (int i = spots.Count - 1; i > 0; i--) { int j = rnd.Next(i + 1); int[] t = spots[i]; spots[i] = spots[j]; spots[j] = t; }
        int[] best = null; int bestCross = -1, looked = 0;
        foreach (int[] s in spots) {
            int cross = 0; bool ok = true;
            for (int k = 0; k < w.Length; k++) {
                char ch = g[s[0] + s[2] * k, s[1] + s[3] * k];
                if (ch == '\0') continue;
                if (ch != w[k]) { ok = false; break; }
                cross++;
            }
            if (!ok || cross == w.Length) continue;   // never lay a word right on top of another
            // Harder puzzles like words that cross; easy ones take the first good place.
            if (level <= 0) { best = s; break; }
            if (cross > bestCross) { best = s; bestCross = cross; }
            if (++looked >= 12) break;
        }
        if (best == null) return null;
        for (int k = 0; k < w.Length; k++) g[best[0] + best[2] * k, best[1] + best[3] * k] = w[k];
        return new Placed { Word = w, Row = best[0], Col = best[1], DR = best[2], DC = best[3] };
    }

    /// <summary>The answer's letters in a new order, never the answer itself (unless every letter is
    /// the same, when it can't be). keepSpaces keeps the gaps between words where they were.</summary>
    public static string Scramble(string answer, bool keepSpaces, int seed) {
        Random rnd = new Random(seed);
        List<char> letters = new List<char>();
        StringBuilder pattern = new StringBuilder();
        foreach (char c0 in (answer ?? "").Trim().ToUpperInvariant()) {
            if (char.IsLetterOrDigit(c0)) { letters.Add(c0); pattern.Append('#'); }
            else if (char.IsWhiteSpace(c0) && pattern.Length > 0 && pattern[pattern.Length - 1] != ' ') pattern.Append(' ');
        }
        string plain = new string(letters.ToArray());
        char[] best = letters.ToArray();
        if (letters.Distinct().Count() > 1) {
            string[] words = Fill(pattern.ToString(), letters.ToArray()).Split(' ');
            for (int tries = 0; tries < 300; tries++) {
                char[] a = letters.ToArray();
                for (int i = a.Length - 1; i > 0; i--) { int j = rnd.Next(i + 1); char t = a[i]; a[i] = a[j]; a[j] = t; }
                if (new string(a) == plain) continue;
                best = a;
                // Better still if no word of the answer is left as it was (or only moved one letter).
                if (tries < 200 && keepSpaces) {
                    string[] got = Fill(pattern.ToString(), a).Split(' ');
                    bool same = false;
                    for (int k = 0; k < got.Length && k < words.Length; k++) if (words[k].Length > 2 && got[k] == words[k]) same = true;
                    if (same) continue;
                }
                break;
            }
        }
        return keepSpaces ? Fill(pattern.ToString(), best) : new string(best);
    }

    static string Fill(string pattern, char[] letters) {
        StringBuilder b = new StringBuilder(); int i = 0;
        foreach (char c in pattern.TrimEnd()) { if (c == '#') b.Append(i < letters.Length ? letters[i++] : '?'); else b.Append(' '); }
        return b.ToString();
    }

    public static bool CanScramble(string answer) {
        return (answer ?? "").ToUpperInvariant().Where(char.IsLetterOrDigit).Distinct().Count() > 1;
    }
}

// ---------------------------------------------------------------------------
//  Word documents (.docx), written directly
// ---------------------------------------------------------------------------
public class Docx {
    const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    readonly StringBuilder body = new StringBuilder();
    readonly List<KeyValuePair<string, byte[]>> media = new List<KeyValuePair<string, byte[]>>();
    int nextId = 1;

    public string Accent = "2F5C8F";
    public string Soft = "6B7280";
    public int FontSize = 12;          // points
    public bool Letter;                // US Letter instead of A4
    public string Footer = "";

    public int PageWidth { get { return Letter ? 12240 : 11906; } }
    public int PageHeight { get { return Letter ? 15840 : 16838; } }
    public const int Margin = 1021;    // 1.8 cm
    public int TextWidth { get { return PageWidth - 2 * Margin; } }

    public static string Esc(string s) {
        if (s == null) return "";
        StringBuilder b = new StringBuilder(s.Length);
        foreach (char c in s) {
            if (c == '&') b.Append("&amp;"); else if (c == '<') b.Append("&lt;"); else if (c == '>') b.Append("&gt;");
            else if (c == '"') b.Append("&quot;");
            else if (c < 0x20 && c != '\t' && c != '\n' && c != '\r') continue;
            else b.Append(c);
        }
        return b.ToString();
    }

    /// <summary>A run of text. spacing: extra room between letters, in twentieths of a point.</summary>
    public string Run(string text, bool bold = false, bool italic = false, double size = 0, string color = null, int spacing = 0, string font = null) {
        StringBuilder rpr = new StringBuilder();
        if (font != null) rpr.Append("<w:rFonts w:ascii=\"" + font + "\" w:hAnsi=\"" + font + "\" w:cs=\"" + font + "\"/>");
        if (bold) rpr.Append("<w:b/>");
        if (italic) rpr.Append("<w:i/>");
        if (color != null) rpr.Append("<w:color w:val=\"" + color + "\"/>");
        if (spacing != 0) rpr.Append("<w:spacing w:val=\"" + spacing + "\"/>");
        if (size > 0) { int hp = (int)Math.Round(size * 2); rpr.Append("<w:sz w:val=\"" + hp + "\"/><w:szCs w:val=\"" + hp + "\"/>"); }
        string pr = rpr.Length > 0 ? "<w:rPr>" + rpr + "</w:rPr>" : "";
        StringBuilder r = new StringBuilder();
        string[] lines = (text ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        for (int i = 0; i < lines.Length; i++) {
            if (i > 0) r.Append("<w:br/>");
            string[] tabs = lines[i].Split('\t');
            for (int j = 0; j < tabs.Length; j++) {
                if (j > 0) r.Append("<w:tab/>");
                if (tabs[j].Length > 0) r.Append("<w:t xml:space=\"preserve\">" + Esc(tabs[j]) + "</w:t>");
            }
        }
        return "<w:r>" + pr + r + "</w:r>";
    }
    public string Tab() { return "<w:r><w:tab/></w:r>"; }

    /// <summary>A paragraph. style: Title, Subtitle, Heading1 or null.</summary>
    public string Para(string runs, string style = null, string align = null, bool keepNext = false,
                       int before = -1, int after = -1, string tabs = null) {
        StringBuilder p = new StringBuilder();
        if (style != null) p.Append("<w:pStyle w:val=\"" + style + "\"/>");
        if (keepNext) p.Append("<w:keepNext/>");
        if (tabs != null) p.Append("<w:tabs>" + tabs + "</w:tabs>");
        if (before >= 0 || after >= 0)
            p.Append("<w:spacing" + (before >= 0 ? " w:before=\"" + before + "\"" : "") + (after >= 0 ? " w:after=\"" + after + "\"" : "") + "/>");
        if (align != null) p.Append("<w:jc w:val=\"" + align + "\"/>");
        return "<w:p>" + (p.Length > 0 ? "<w:pPr>" + p + "</w:pPr>" : "") + runs + "</w:p>";
    }

    /// <summary>A right-aligned tab stop with a line of underscores up to it (for writing on).</summary>
    public string LineTab(int pos) { return "<w:tab w:val=\"right\" w:leader=\"underscore\" w:pos=\"" + pos + "\"/>"; }

    public void Add(string xml) { body.Append(xml); }

    /// <summary>A PNG picture run, fitted inside maxW x maxH (twips).</summary>
    public string Picture(byte[] png, int pxW, int pxH, int maxW, int maxH) {
        if (png == null || png.Length == 0 || pxW <= 0 || pxH <= 0) return "";
        double scale = Math.Min((double)maxW / pxW, (double)maxH / pxH);
        long cx = (long)(pxW * scale * 635), cy = (long)(pxH * scale * 635);   // twips to EMU
        media.Add(new KeyValuePair<string, byte[]>("image" + (media.Count + 1) + ".png", png));
        string rid = "rIdImg" + media.Count;
        int id = nextId++;
        return "<w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"" + cx + "\" cy=\"" + cy + "\"/>" +
               "<wp:docPr id=\"" + id + "\" name=\"Picture " + id + "\"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"1\"/></wp:cNvGraphicFramePr>" +
               "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic>" +
               "<pic:nvPicPr><pic:cNvPr id=\"" + id + "\" name=\"Picture " + id + "\"/><pic:cNvPicPr/></pic:nvPicPr>" +
               "<pic:blipFill><a:blip r:embed=\"" + rid + "\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
               "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"" + cx + "\" cy=\"" + cy + "\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr>" +
               "</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
    }

    /// <summary>A table. cells[row][col] hold paragraph XML. widths in twips. The order of the elements matters to Word.</summary>
    public string Table(List<string[]> cells, int[] widths, bool borders, int rowHeight = 0, string valign = "center", string borderColor = "BFBFBF") {
        StringBuilder t = new StringBuilder("<w:tbl><w:tblPr><w:tblW w:w=\"" + widths.Sum() + "\" w:type=\"dxa\"/><w:jc w:val=\"center\"/>");
        string b = borders ? "single" : "nil";
        string col = borders ? " w:sz=\"6\" w:space=\"0\" w:color=\"" + borderColor + "\"" : "";
        t.Append("<w:tblBorders><w:top w:val=\"" + b + "\"" + col + "/><w:left w:val=\"" + b + "\"" + col + "/><w:bottom w:val=\"" + b + "\"" + col +
                 "/><w:right w:val=\"" + b + "\"" + col + "/><w:insideH w:val=\"" + b + "\"" + col + "/><w:insideV w:val=\"" + b + "\"" + col + "/></w:tblBorders>");
        t.Append("<w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:top w:w=\"80\" w:type=\"dxa\"/><w:left w:w=\"110\" w:type=\"dxa\"/><w:bottom w:w=\"80\" w:type=\"dxa\"/><w:right w:w=\"110\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tblGrid>");
        foreach (int w in widths) t.Append("<w:gridCol w:w=\"" + w + "\"/>");
        t.Append("</w:tblGrid>");
        foreach (string[] row in cells) {
            t.Append("<w:tr><w:trPr><w:cantSplit/>");
            if (rowHeight > 0) t.Append("<w:trHeight w:val=\"" + rowHeight + "\" w:hRule=\"atLeast\"/>");
            t.Append("</w:trPr>");
            for (int c = 0; c < widths.Length; c++) {
                string x = c < row.Length && !string.IsNullOrEmpty(row[c]) ? row[c] : "<w:p/>";
                t.Append("<w:tc><w:tcPr><w:tcW w:w=\"" + widths[c] + "\" w:type=\"dxa\"/><w:vAlign w:val=\"" + valign + "\"/></w:tcPr>" + x + "</w:tc>");
            }
            t.Append("</w:tr>");
        }
        t.Append("</w:tbl>");
        return t.ToString();
    }

    /// <summary>A word search grid: one letter a cell, square cells, a border round the outside.
    /// mark (row * size + col) shades a cell and makes its letter bold; with dim, the other letters go grey.</summary>
    public string Grid(string[] rows, bool[] mark, int cellTw, double fontPt, string markFill, bool dim) {
        int n = rows.Length;
        StringBuilder t = new StringBuilder("<w:tbl><w:tblPr><w:tblW w:w=\"" + (n * cellTw) + "\" w:type=\"dxa\"/><w:jc w:val=\"center\"/>");
        string bd = " w:sz=\"12\" w:space=\"0\" w:color=\"333333\"";
        t.Append("<w:tblBorders><w:top w:val=\"single\"" + bd + "/><w:left w:val=\"single\"" + bd + "/><w:bottom w:val=\"single\"" + bd + "/><w:right w:val=\"single\"" + bd +
                 "/><w:insideH w:val=\"nil\"/><w:insideV w:val=\"nil\"/></w:tblBorders>");
        t.Append("<w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:top w:w=\"0\" w:type=\"dxa\"/><w:left w:w=\"0\" w:type=\"dxa\"/><w:bottom w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"0\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tblGrid>");
        for (int c = 0; c < n; c++) t.Append("<w:gridCol w:w=\"" + cellTw + "\"/>");
        t.Append("</w:tblGrid>");
        int hp = (int)Math.Round(fontPt * 2);
        for (int r = 0; r < n; r++) {
            t.Append("<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val=\"" + cellTw + "\" w:hRule=\"exact\"/></w:trPr>");
            for (int c = 0; c < n; c++) {
                bool m = mark != null && mark[r * n + c];
                t.Append("<w:tc><w:tcPr><w:tcW w:w=\"" + cellTw + "\" w:type=\"dxa\"/>");
                if (m) t.Append("<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"" + markFill + "\"/>");
                t.Append("<w:vAlign w:val=\"center\"/></w:tcPr><w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/><w:jc w:val=\"center\"/></w:pPr>");
                t.Append("<w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Arial\"/>" + (m ? "<w:b/>" : "") +
                         "<w:color w:val=\"" + (dim && !m ? "A6A6A6" : "1A1A1A") + "\"/><w:sz w:val=\"" + hp + "\"/><w:szCs w:val=\"" + hp + "\"/></w:rPr>" +
                         "<w:t>" + Esc(rows[r][c].ToString()) + "</w:t></w:r></w:p></w:tc>");
            }
            t.Append("</w:tr>");
        }
        t.Append("</w:tbl>");
        return t.ToString();
    }

    string Styles() {
        int hp = FontSize * 2;
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<w:styles xmlns:w=\"" + W + "\">" +
            "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Calibri\" w:hAnsi=\"Calibri\" w:eastAsia=\"Calibri\" w:cs=\"Calibri\"/>" +
            "<w:sz w:val=\"" + hp + "\"/><w:szCs w:val=\"" + hp + "\"/><w:lang w:val=\"en-GB\"/></w:rPr></w:rPrDefault>" +
            "<w:pPrDefault><w:pPr><w:spacing w:after=\"80\" w:line=\"264\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>" +
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:qFormat/></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Title\"><w:name w:val=\"Title\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:qFormat/>" +
            "<w:pPr><w:spacing w:after=\"40\"/><w:jc w:val=\"center\"/></w:pPr><w:rPr><w:b/><w:color w:val=\"" + Accent + "\"/><w:sz w:val=\"52\"/><w:szCs w:val=\"52\"/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Subtitle\"><w:name w:val=\"Subtitle\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:qFormat/>" +
            "<w:pPr><w:spacing w:after=\"240\"/><w:jc w:val=\"center\"/></w:pPr><w:rPr><w:color w:val=\"" + Soft + "\"/><w:sz w:val=\"26\"/><w:szCs w:val=\"26\"/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Footer\"><w:name w:val=\"footer\"/><w:basedOn w:val=\"Normal\"/>" +
            "<w:rPr><w:color w:val=\"" + Soft + "\"/><w:sz w:val=\"18\"/><w:szCs w:val=\"18\"/></w:rPr></w:style>" +
            "</w:styles>";
    }

    public void Save(string path) {
        string ns = "xmlns:w=\"" + W + "\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
                    "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
                    "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
                    "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"";
        string sect = "<w:sectPr><w:footerReference w:type=\"default\" r:id=\"rIdFooter\"/><w:pgSz w:w=\"" + PageWidth + "\" w:h=\"" + PageHeight + "\"/>" +
                      "<w:pgMar w:top=\"" + Margin + "\" w:right=\"" + Margin + "\" w:bottom=\"" + Margin + "\" w:left=\"" + Margin +
                      "\" w:header=\"567\" w:footer=\"567\" w:gutter=\"0\"/></w:sectPr>";
        string doc = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document " + ns + "><w:body>" + body + sect + "</w:body></w:document>";
        string footer = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:ftr " + ns + "><w:p><w:pPr><w:pStyle w:val=\"Footer\"/><w:jc w:val=\"center\"/></w:pPr>" +
                        Run((Footer.Length > 0 ? Footer + "   ·   " : "") + "Page ") +
                        "<w:fldSimple w:instr=\" PAGE \"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:ftr>";
        StringBuilder rels = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
        rels.Append("<Relationship Id=\"rIdStyles\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>");
        rels.Append("<Relationship Id=\"rIdFooter\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer\" Target=\"footer1.xml\"/>");
        for (int i = 0; i < media.Count; i++)
            rels.Append("<Relationship Id=\"rIdImg" + (i + 1) + "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/" + media[i].Key + "\"/>");
        rels.Append("</Relationships>");
        string types = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
            "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
            "<Default Extension=\"png\" ContentType=\"image/png\"/>" +
            "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
            "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>" +
            "<Override PartName=\"/word/footer1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml\"/>" +
            "<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/></Types>";
        string root = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
            "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/></Relationships>";
        string now = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);
        string core = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" " +
            "xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">" +
            "<dc:title>" + Esc(Footer) + "</dc:title><dc:creator>Puzzle Maker</dc:creator>" +
            "<dcterms:created xsi:type=\"dcterms:W3CDTF\">" + now + "</dcterms:created><dcterms:modified xsi:type=\"dcterms:W3CDTF\">" + now + "</dcterms:modified></cp:coreProperties>";

        string tmp = path + ".tmp";
        using (FileStream fs = File.Create(tmp))
        using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create)) {
            Put(zip, "[Content_Types].xml", types);
            Put(zip, "_rels/.rels", root);
            Put(zip, "docProps/core.xml", core);
            Put(zip, "word/document.xml", doc);
            Put(zip, "word/styles.xml", Styles());
            Put(zip, "word/footer1.xml", footer);
            Put(zip, "word/_rels/document.xml.rels", rels.ToString());
            foreach (var m in media) {
                ZipArchiveEntry e = zip.CreateEntry("word/media/" + m.Key, CompressionLevel.NoCompression);
                using (Stream s = e.Open()) s.Write(m.Value, 0, m.Value.Length);
            }
        }
        try {
            if (File.Exists(path)) File.Delete(path);
            File.Move(tmp, path);
        } catch { try { File.Delete(tmp); } catch { /* best effort: the temp file may already be gone; the real error is thrown on */ } throw; }
    }

    static void Put(ZipArchive zip, string name, string text) {
        ZipArchiveEntry e = zip.CreateEntry(name, CompressionLevel.Optimal);
        using (Stream s = e.Open()) { byte[] b = new UTF8Encoding(false).GetBytes(text); s.Write(b, 0, b.Length); }
    }
}
}
'@
}
#endregion CORE
function Write-AppLog {
    param([string]$Message)
    try { Add-Content -LiteralPath $script:LogPath -Value ('{0}  {1}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $Message) -Encoding UTF8 }
    catch { Write-Verbose "Couldn't write the log: $($_.Exception.Message)" }
}

function Get-AssetImage {
    <# A frozen image for a WPF Image or window Icon, or $null if the asset is missing. #>
    param([string]$Name)
    $path = Join-Path $script:AssetsDir $Name
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    if ($Name -like '*.ico') { return [Windows.Media.Imaging.BitmapFrame]::Create((New-Object IO.MemoryStream (, [IO.File]::ReadAllBytes($path))), 'None', 'OnLoad') }   # every size of the .ico, so the taskbar and title bar get a sharp, full-size icon
    $img = New-Object Windows.Media.Imaging.BitmapImage
    $img.BeginInit()
    $img.StreamSource = New-Object IO.MemoryStream (, [IO.File]::ReadAllBytes($path))
    $img.CacheOption = 'OnLoad'
    $img.EndInit(); $img.Freeze()
    return $img
}

function Get-AppSetting {
    <# Settings from settings.json in the data folder, with the defaults for anything unset. #>
    $s = [ordered]@{
        Look         = 'System'   # Light, Dark or System (the same as Windows)
        OutputFolder = ''         # where Word sheets go, each puzzle in a folder of its own; blank until chosen
        Paper        = 'A4'       # A4 or Letter
        Window       = ''         # left,top,width,height,maximised
        LastTab      = '0'
        SizeVersion  = ''         # '2' once the window has had the bigger v1.00 size
    }
    if (Test-Path -LiteralPath $script:SettingsPath) {
        try {
            $j = Get-Content -LiteralPath $script:SettingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($p in $j.PSObject.Properties) { if ($s.Contains($p.Name)) { $s[$p.Name] = [string]$p.Value } }
        } catch { Write-AppLog "settings.json couldn't be read: $($_.Exception.Message)" }
    }
    return $s
}

function Save-AppSetting {
    try { ConvertTo-Json -InputObject ([pscustomobject]$script:Settings) -Depth 3 | Set-Content -LiteralPath $script:SettingsPath -Encoding UTF8 }
    catch { Write-AppLog "settings.json couldn't be saved: $($_.Exception.Message)" }
}

# ---------------------------------------------------------------------------
#  Look: Light, Dark or System (follow Windows), used from the next start.
#  The colour is fixed: it's chosen when the app is built, not in Settings.
#  The light and dark shades are worked out from it. ($script:AccentColour is set near the top of this script.)
# ---------------------------------------------------------------------------
$script:Settings = Get-AppSetting
if ($env:PZM_LOOK -in 'Light', 'Dark') { $script:Settings.Look = $env:PZM_LOOK }
function Test-DarkLook {
    switch ($script:Settings.Look) {
        'Dark' { return $true }
        'System' {
            try { return ([int](Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -Name AppsUseLightTheme -ErrorAction Stop).AppsUseLightTheme -eq 0) }
            catch { return $false }  # deliberate: the Windows light/dark setting cannot be read, so the light look
        }
        default { return $false }
    }
}
$script:Dark = Test-DarkLook
function Get-Mix([string]$A, [string]$B, [double]$Part) {
    <# Colour A mixed with colour B: Part 0 is all B, 1 is all A. #>
    $ca = [Windows.Media.ColorConverter]::ConvertFromString($A); $cb = [Windows.Media.ColorConverter]::ConvertFromString($B)
    $m = { param($x, $y) [byte][Math]::Round($x * $Part + $y * (1 - $Part)) }
    return '#{0:X2}{1:X2}{2:X2}' -f (& $m $ca.R $cb.R), (& $m $ca.G $cb.G), (& $m $ca.B $cb.B)
}
$tint = if ($script:Dark) {
    @{ Accent = (Get-Mix $script:AccentColour '#FFFFFF' 0.55); Select = (Get-Mix $script:AccentColour '#121418' 0.45); Hover = (Get-Mix $script:AccentColour '#121418' 0.22); Band = (Get-Mix $script:AccentColour '#121418' 0.16) }
} else {
    @{ Accent = $script:AccentColour; Select = (Get-Mix $script:AccentColour '#FFFFFF' 0.16); Hover = (Get-Mix $script:AccentColour '#FFFFFF' 0.07); Band = (Get-Mix $script:AccentColour '#FFFFFF' 0.12) }
}
$script:Palette = if ($script:Dark) {
    @{ Page = '#121418'; Card = '#1A1D23'; Line = '#2C313A'; ScrollThumb = '#2C313A'; Ink = '#E6E9EF'; Soft = '#9AA2B1'; AccentInk = '#FFFFFF'
       Field = '#101216'; Good = '#4CC38A'; Warn = '#E8A93E'; Bad = '#F07178'; Gold = '#F2B33D' }
} else {
    @{ Page = '#F4F5F8'; Card = '#FFFFFF'; Line = '#D9DCE4'; ScrollThumb = '#868C99'; Ink = '#1B1F27'; Soft = '#5A6170'; AccentInk = '#FFFFFF'
       Field = '#FFFFFF'; Good = '#1E8A57'; Warn = '#9A5B00'; Bad = '#B3261E'; Gold = '#B7791F' }
}
foreach ($k in $tint.Keys) { $script:Palette[$k] = $tint[$k] }
if ($script:Dark) { $script:Palette.AccentInk = '#0F1622' }   # dark writing on the light accent, so buttons and ticks stay readable
$script:BrushConv = New-Object Windows.Media.BrushConverter
function Get-Brush([string]$Key) { return $script:BrushConv.ConvertFromString($script:Palette[$Key]) }

function Set-TitleBar([Windows.Window]$Window) {
    <# A dark title bar in the dark look (Windows 10 20H1 and later; older Windows ignores it). #>
    if (-not $script:Dark) { return }
    try {
        if (-not ('PzmDwm' -as [type])) { Add-Type -Namespace '' -Name 'PzmDwm' -MemberDefinition '[DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(System.IntPtr h, int a, ref int v, int s);' }
        $h = (New-Object Windows.Interop.WindowInteropHelper $Window).EnsureHandle()
        $on = 1; [void][PzmDwm]::DwmSetWindowAttribute($h, 20, [ref]$on, 4)
    } catch { Write-Verbose 'no dark title bar' }
}

function Expand-Xaml([string]$Xaml) {
    <# Puts the look's colours into a window's XAML ({Page}, {Ink} ...) and the shared styles in place of STYLES. #>
    $Xaml = $Xaml.Replace('STYLES', $script:Styles)
    foreach ($k in $script:Palette.Keys) { $Xaml = $Xaml.Replace("{$k}", $script:Palette[$k]) }
    return $Xaml
}

function New-XamlWindow {
    param([Parameter(Mandatory)][string]$Xaml, [Windows.Window]$Owner)
    $w = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader ([xml](Expand-Xaml $Xaml))))
    if ($Owner) { $w.Owner = $Owner; $w.Icon = $Owner.Icon }
    elseif ($script:AppIcon) { $w.Icon = $script:AppIcon }
    $w.Add_SourceInitialized({ Set-TitleBar $this })
    return $w
}
$script:AppIcon = Get-AssetImage 'Puzzle-Maker.ico'

# The little x inside a type-in box empties it (any TextBox using the ClearBox style).
[Windows.EventManager]::RegisterClassHandler([Windows.Controls.TextBox], [Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]{
        param($s, $e)
        if ($e.OriginalSource -is [Windows.Controls.Button] -and $e.OriginalSource.Name -eq 'ClearX') { $s.Clear(); [void]$s.Focus(); $e.Handled = $true }
    })

# Shared styles: rounded buttons (normal and accent), slim scroll bars, text boxes (ClearBox has
# its own clear button), tick boxes, round choice buttons, drop-down lists, list rows, menus and the calendar.
$script:Styles = @'
    <Style TargetType="Button">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Background" Value="{Card}"/><Setter Property="BorderBrush" Value="{Line}"/>
      <Setter Property="Padding" Value="14,6"/><Setter Property="Margin" Value="0,0,8,0"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="B" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="6" Padding="{TemplateBinding Padding}" RenderTransformOrigin="0.5,0.5">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsPressed" Value="True">
            <Setter TargetName="B" Property="Background" Value="{Select}"/><Setter TargetName="B" Property="BorderBrush" Value="{Accent}"/>
            <Setter TargetName="B" Property="RenderTransform"><Setter.Value><ScaleTransform ScaleX="0.96" ScaleY="0.96"/></Setter.Value></Setter>
          </Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Opacity" Value="0.5"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Accent" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Background" Value="{Accent}"/><Setter Property="Foreground" Value="{AccentInk}"/><Setter Property="BorderBrush" Value="{Accent}"/><Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="B" Background="{TemplateBinding Background}" BorderThickness="0" CornerRadius="6" Padding="{TemplateBinding Padding}" RenderTransformOrigin="0.5,0.5">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Opacity" Value="0.88"/></Trigger>
          <Trigger Property="IsPressed" Value="True">
            <Setter TargetName="B" Property="Opacity" Value="0.7"/>
            <Setter TargetName="B" Property="RenderTransform"><Setter.Value><ScaleTransform ScaleX="0.96" ScaleY="0.96"/></Setter.Value></Setter>
          </Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Opacity" Value="0.45"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Small" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Padding" Value="9,4"/><Setter Property="Margin" Value="0,0,6,0"/><Setter Property="FontSize" Value="13"/>
    </Style>
    <Style x:Key="Icon" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Padding" Value="8,5"/><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="FontFamily" Value="Segoe MDL2 Assets"/><Setter Property="FontSize" Value="13"/>
    </Style>
    <Style x:Key="BuThumb" TargetType="Thumb">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Thumb">
        <Border x:Name="T" CornerRadius="4" Background="{ScrollThumb}"/>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="T" Property="Background" Value="{Soft}"/></Trigger>
          <Trigger Property="IsDragging" Value="True"><Setter TargetName="T" Property="Background" Value="{Accent}"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="BuPage" TargetType="RepeatButton">
      <Setter Property="Focusable" Value="False"/><Setter Property="IsTabStop" Value="False"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RepeatButton"><Border Background="Transparent"/></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ScrollBar">
      <Setter Property="Background" Value="Transparent"/>
      <Style.Triggers>
        <Trigger Property="Orientation" Value="Vertical">
          <Setter Property="Width" Value="12"/><Setter Property="MinWidth" Value="12"/>
          <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ScrollBar">
            <Grid Background="Transparent">
              <Track x:Name="PART_Track" IsDirectionReversed="True" Width="6" HorizontalAlignment="Center" Margin="0,3">
                <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource BuPage}" Command="ScrollBar.PageUpCommand"/></Track.DecreaseRepeatButton>
                <Track.Thumb><Thumb Style="{StaticResource BuThumb}"/></Track.Thumb>
                <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource BuPage}" Command="ScrollBar.PageDownCommand"/></Track.IncreaseRepeatButton>
              </Track>
            </Grid>
            <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="PART_Track" Property="Width" Value="9"/></Trigger></ControlTemplate.Triggers>
          </ControlTemplate></Setter.Value></Setter>
        </Trigger>
        <Trigger Property="Orientation" Value="Horizontal">
          <Setter Property="Height" Value="12"/><Setter Property="MinHeight" Value="12"/>
          <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ScrollBar">
            <Grid Background="Transparent">
              <Track x:Name="PART_Track" Height="6" VerticalAlignment="Center" Margin="3,0">
                <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource BuPage}" Command="ScrollBar.PageLeftCommand"/></Track.DecreaseRepeatButton>
                <Track.Thumb><Thumb Style="{StaticResource BuThumb}"/></Track.Thumb>
                <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource BuPage}" Command="ScrollBar.PageRightCommand"/></Track.IncreaseRepeatButton>
              </Track>
            </Grid>
            <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="PART_Track" Property="Height" Value="9"/></Trigger></ControlTemplate.Triggers>
          </ControlTemplate></Setter.Value></Setter>
        </Trigger>
      </Style.Triggers>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="{Field}"/><Setter Property="Foreground" Value="{Ink}"/><Setter Property="BorderBrush" Value="{Line}"/>
      <Setter Property="CaretBrush" Value="{Ink}"/><Setter Property="Padding" Value="8,0"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TextBox">
        <Border x:Name="B" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="6">
          <ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{Accent}"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Opacity" Value="0.5"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="CheckBox">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Margin" Value="0,8,0,0"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
        <StackPanel Orientation="Horizontal" Background="Transparent">
          <Border x:Name="Box" Width="18" Height="18" CornerRadius="4" Background="{Field}" BorderBrush="{Line}" BorderThickness="1" VerticalAlignment="Center">
            <TextBlock x:Name="Tick" Text="&#xE73E;" FontFamily="Segoe MDL2 Assets" FontSize="11" Foreground="{AccentInk}" HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Collapsed"/>
          </Border>
          <ContentPresenter Margin="10,0,0,0" VerticalAlignment="Center"/>
        </StackPanel>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Box" Property="BorderBrush" Value="{Accent}"/></Trigger>
          <Trigger Property="IsChecked" Value="True">
            <Setter TargetName="Box" Property="Background" Value="{Accent}"/><Setter TargetName="Box" Property="BorderBrush" Value="{Accent}"/>
            <Setter TargetName="Tick" Property="Visibility" Value="Visible"/>
          </Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.5"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="ComboToggle" TargetType="ToggleButton">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToggleButton">
        <Border x:Name="B" Background="{Field}" BorderBrush="{Line}" BorderThickness="1" CornerRadius="6">
          <TextBlock Text="&#xE70D;" FontFamily="Segoe MDL2 Assets" FontSize="10" Foreground="{Soft}" HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,12,0"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{Accent}"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ComboBox">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Height" Value="32"/><Setter Property="Cursor" Value="Hand"/><Setter Property="Margin" Value="0,4,0,0"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBox">
        <Grid>
          <ToggleButton Style="{StaticResource ComboToggle}" Focusable="False" ClickMode="Press"
                        IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}"/>
          <ContentPresenter Content="{TemplateBinding SelectionBoxItem}" Margin="10,0,32,0" VerticalAlignment="Center" IsHitTestVisible="False"/>
          <Popup IsOpen="{TemplateBinding IsDropDownOpen}" Placement="Bottom" AllowsTransparency="True" Focusable="False" PopupAnimation="Fade">
            <Border Background="{Card}" BorderBrush="{Line}" BorderThickness="1" CornerRadius="6" Padding="4" Margin="0,4,0,0"
                    MinWidth="{Binding ActualWidth, RelativeSource={RelativeSource TemplatedParent}}">
              <ScrollViewer MaxHeight="360" VerticalScrollBarVisibility="Auto"><ItemsPresenter/></ScrollViewer>
            </Border>
          </Popup>
        </Grid>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ComboBoxItem">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBoxItem">
        <Border x:Name="B" Background="Transparent" Padding="10,7" CornerRadius="4"><ContentPresenter/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsHighlighted" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsSelected" Value="True"><Setter TargetName="B" Property="Background" Value="{Select}"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ListBoxItem">
      <Setter Property="Padding" Value="0"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="Foreground" Value="{Ink}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
        <Border x:Name="B" Background="Transparent" Padding="10,7" CornerRadius="6" Margin="0,0,0,2"><ContentPresenter/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsSelected" Value="True"><Setter TargetName="B" Property="Background" Value="{Select}"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ContextMenu">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ContextMenu">
        <Border Background="{Card}" BorderBrush="{Line}" BorderThickness="1" CornerRadius="6" Padding="4"><StackPanel IsItemsHost="True"/></Border>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="MenuItem">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="MenuItem">
        <Border x:Name="B" Background="Transparent" Padding="12,7" CornerRadius="4"><ContentPresenter ContentSource="Header"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsHighlighted" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.5"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Head" TargetType="TextBlock">
      <Setter Property="FontSize" Value="15"/><Setter Property="FontWeight" Value="SemiBold"/>
    </Style>
    <Style x:Key="Label" TargetType="TextBlock">
      <Setter Property="Foreground" Value="{Soft}"/><Setter Property="Margin" Value="0,10,0,4"/>
    </Style>
    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="{Card}"/><Setter Property="BorderBrush" Value="{Line}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="8"/>
    </Style>
    <!-- The date calendar, in the app's own look (Windows' one stays light in the dark look) -->
    <Style x:Key="CalNav" TargetType="Button">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Cursor" Value="Hand"/><Setter Property="Focusable" Value="False"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="B" Background="Transparent" CornerRadius="4" Padding="8,5"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Opacity" Value="0.4"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="CalDay" TargetType="CalendarDayButton">
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CalendarDayButton">
        <Border x:Name="B" Background="Transparent" BorderBrush="Transparent" BorderThickness="1" CornerRadius="4" Margin="1" MinWidth="32" MinHeight="30">
          <TextBlock x:Name="T" Text="{TemplateBinding Content}" Foreground="{Ink}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsInactive" Value="True"><Setter TargetName="T" Property="Foreground" Value="{Soft}"/><Setter TargetName="T" Property="Opacity" Value="0.55"/></Trigger>
          <Trigger Property="IsToday" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{Accent}"/></Trigger>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsSelected" Value="True"><Setter TargetName="B" Property="Background" Value="{Accent}"/><Setter TargetName="T" Property="Foreground" Value="{AccentInk}"/><Setter TargetName="T" Property="Opacity" Value="1"/></Trigger>
          <Trigger Property="IsBlackedOut" Value="True"><Setter TargetName="T" Property="Opacity" Value="0.3"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="CalMonth" TargetType="CalendarButton">
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CalendarButton">
        <Border x:Name="B" Background="Transparent" CornerRadius="4" Margin="2" MinWidth="54" MinHeight="44">
          <TextBlock x:Name="T" Text="{TemplateBinding Content}" Foreground="{Ink}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsInactive" Value="True"><Setter TargetName="T" Property="Foreground" Value="{Soft}"/></Trigger>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="HasSelectedDays" Value="True"><Setter TargetName="B" Property="Background" Value="{Select}"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="CalItem" TargetType="CalendarItem">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CalendarItem">
        <ControlTemplate.Resources>
          <DataTemplate x:Key="{x:Static CalendarItem.DayTitleTemplateResourceKey}">
            <TextBlock Text="{Binding}" Foreground="{Soft}" FontSize="12" HorizontalAlignment="Center" Margin="0,4,0,4"/>
          </DataTemplate>
        </ControlTemplate.Resources>
        <Grid x:Name="PART_Root">
          <StackPanel>
            <DockPanel Margin="0,0,0,4">
              <Button x:Name="PART_PreviousButton" DockPanel.Dock="Left" Style="{StaticResource CalNav}" Content="&#xE76B;" FontFamily="Segoe MDL2 Assets" FontSize="11"/>
              <Button x:Name="PART_NextButton" DockPanel.Dock="Right" Style="{StaticResource CalNav}" Content="&#xE76C;" FontFamily="Segoe MDL2 Assets" FontSize="11"/>
              <Button x:Name="PART_HeaderButton" Style="{StaticResource CalNav}" FontWeight="SemiBold"/>
            </DockPanel>
            <Grid>
            <Grid x:Name="PART_MonthView" Visibility="Visible">
              <Grid.RowDefinitions><RowDefinition/><RowDefinition/><RowDefinition/><RowDefinition/><RowDefinition/><RowDefinition/><RowDefinition/></Grid.RowDefinitions>
              <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/></Grid.ColumnDefinitions>
            </Grid>
            <Grid x:Name="PART_YearView" Visibility="Hidden">
              <Grid.RowDefinitions><RowDefinition/><RowDefinition/><RowDefinition/></Grid.RowDefinitions>
              <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/></Grid.ColumnDefinitions>
            </Grid>
            </Grid>
          </StackPanel>
          <Rectangle x:Name="PART_DisabledVisual" Visibility="Collapsed"/>
        </Grid>
        <ControlTemplate.Triggers>
          <DataTrigger Binding="{Binding DisplayMode, RelativeSource={RelativeSource FindAncestor, AncestorType={x:Type Calendar}}}" Value="Year">
            <Setter TargetName="PART_MonthView" Property="Visibility" Value="Collapsed"/><Setter TargetName="PART_YearView" Property="Visibility" Value="Visible"/>
          </DataTrigger>
          <DataTrigger Binding="{Binding DisplayMode, RelativeSource={RelativeSource FindAncestor, AncestorType={x:Type Calendar}}}" Value="Decade">
            <Setter TargetName="PART_MonthView" Property="Visibility" Value="Collapsed"/><Setter TargetName="PART_YearView" Property="Visibility" Value="Visible"/>
          </DataTrigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="Calendar">
      <Setter Property="CalendarItemStyle" Value="{StaticResource CalItem}"/>
      <Setter Property="CalendarDayButtonStyle" Value="{StaticResource CalDay}"/>
      <Setter Property="CalendarButtonStyle" Value="{StaticResource CalMonth}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Calendar">
        <StackPanel x:Name="PART_Root" Margin="4"><CalendarItem x:Name="PART_CalendarItem" Style="{TemplateBinding CalendarItemStyle}"/></StackPanel>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="ClearBox" TargetType="TextBox" BasedOn="{StaticResource {x:Type TextBox}}">
      <Setter Property="Height" Value="32"/><Setter Property="Padding" Value="8,0,30,0"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TextBox">
        <Border x:Name="B" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="6">
          <Grid>
            <ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/>
            <Button x:Name="ClearX" Content="&#xE711;" FontFamily="Segoe MDL2 Assets" FontSize="10" Foreground="{Soft}" HorizontalAlignment="Right" VerticalAlignment="Top"
                    Margin="0,4,4,0" Width="22" Height="22" Padding="0" Cursor="Hand" ToolTip="Clear" Focusable="False">
              <Button.Template><ControlTemplate TargetType="Button">
                <Border x:Name="C" Background="Transparent" CornerRadius="4"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
                <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="C" Property="Background" Value="{Hover}"/></Trigger></ControlTemplate.Triggers>
              </ControlTemplate></Button.Template>
            </Button>
          </Grid>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="Text" Value=""><Setter TargetName="ClearX" Property="Visibility" Value="Collapsed"/></Trigger>
          <Trigger Property="IsReadOnly" Value="True"><Setter TargetName="ClearX" Property="Visibility" Value="Collapsed"/></Trigger>
          <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{Accent}"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Opacity" Value="0.5"/><Setter TargetName="ClearX" Property="Visibility" Value="Collapsed"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="RadioButton">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Margin" Value="0,8,0,0"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
        <StackPanel Orientation="Horizontal" Background="Transparent">
          <Border x:Name="Ring" Width="18" Height="18" CornerRadius="9" Background="{Field}" BorderBrush="{Line}" BorderThickness="1" VerticalAlignment="Center">
            <Ellipse x:Name="Dot" Width="8" Height="8" Fill="{AccentInk}" Visibility="Collapsed"/>
          </Border>
          <ContentPresenter Margin="10,0,0,0" VerticalAlignment="Center"/>
        </StackPanel>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Ring" Property="BorderBrush" Value="{Accent}"/></Trigger>
          <Trigger Property="IsChecked" Value="True">
            <Setter TargetName="Ring" Property="Background" Value="{Accent}"/><Setter TargetName="Ring" Property="BorderBrush" Value="{Accent}"/>
            <Setter TargetName="Dot" Property="Visibility" Value="Visible"/>
          </Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Section" TargetType="TextBlock">
      <Setter Property="FontSize" Value="13"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Foreground" Value="{Accent}"/><Setter Property="Margin" Value="0,18,0,6"/>
    </Style>
    <Style x:Key="MiniList" TargetType="ListBox">
      <Setter Property="BorderThickness" Value="1"/><Setter Property="BorderBrush" Value="{Line}"/><Setter Property="Background" Value="{Field}"/><Setter Property="Padding" Value="3"/>
      <Setter Property="ScrollViewer.HorizontalScrollBarVisibility" Value="Disabled"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBox">
        <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
          <ScrollViewer Focusable="False" VerticalScrollBarVisibility="Auto"><ItemsPresenter/></ScrollViewer>
        </Border>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
'@

#region MESSAGES
# ---------------------------------------------------------------------------
#  Messages and questions in the app's own look (not Windows' grey MessageBox)
# ---------------------------------------------------------------------------
$script:MessageXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        SizeToContent="Height" Width="560" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="14" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <StackPanel Margin="22,18,22,16">
    <TextBlock x:Name="MsgText" TextWrapping="Wrap" LineHeight="21"/>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,18,0,0">
      <Button x:Name="MsgYes" Style="{StaticResource Accent}" MinWidth="84" IsDefault="True"/>
      <Button x:Name="MsgNo" MinWidth="84" IsCancel="True"/>
      <Button x:Name="MsgCancel" MinWidth="84" Margin="0" Visibility="Collapsed"/>
    </StackPanel>
  </StackPanel>
</Window>
'@

function Show-AppMessage {
    <# A message, or a question (with -NoText: $true for the first button). #>
    param([Parameter(Mandatory)][string]$Text, [string]$Title = $script:AppName, [string]$YesText = 'OK', [string]$NoText,
          [string]$CancelText, [Windows.Window]$Owner = $script:Window)
    $w = New-XamlWindow $script:MessageXaml $Owner
    if (-not $Owner) { $w.WindowStartupLocation = 'CenterScreen' }
    $w.Title = $Title
    $w.FindName('MsgText').Text = $Text
    $yes = $w.FindName('MsgYes'); $no = $w.FindName('MsgNo')
    $yes.Content = $YesText
    if ($NoText) { $no.Content = $NoText } else { $no.Visibility = 'Collapsed'; $yes.Margin = '0'; $yes.IsCancel = $true }
    if ($CancelText) {
        # Three answers: Yes / No / Cancel. Returns the text 'Yes', 'No' or 'Cancel' (closing the box is Cancel).
        $c = $w.FindName('MsgCancel'); $c.Content = $CancelText; $c.Visibility = 'Visible'; $c.IsCancel = $true; $no.IsCancel = $false
        $script:MsgAnswer = 'Cancel'
        $yes.Add_Click({ $script:MsgAnswer = 'Yes'; [Windows.Window]::GetWindow($this).Close() })
        $no.Add_Click({ $script:MsgAnswer = 'No'; [Windows.Window]::GetWindow($this).Close() })
        $c.Add_Click({ [Windows.Window]::GetWindow($this).Close() })
        [void]$w.ShowDialog()
        return $script:MsgAnswer
    }
    $script:MsgAnswer = $false
    $yes.Add_Click({ $script:MsgAnswer = $true; [Windows.Window]::GetWindow($this).Close() })
    $no.Add_Click({ [Windows.Window]::GetWindow($this).Close() })
    [void]$w.ShowDialog()
    return $script:MsgAnswer
}
#endregion MESSAGES

#region ABOUT-BOX
# ---------------------------------------------------------------------------
#  About box (house style): logo, name, version, the one-line description,
#  the copyright and MIT licence, the repo link and where settings live.
# ---------------------------------------------------------------------------
$script:AboutXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        SizeToContent="WidthAndHeight" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="13" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <StackPanel Margin="24" MaxWidth="490">
    <StackPanel Orientation="Horizontal">
      <Image x:Name="AboutLogo" Width="64" Height="64" Margin="0,0,16,0" RenderOptions.BitmapScalingMode="HighQuality"/>
      <StackPanel VerticalAlignment="Center">
        <TextBlock x:Name="AboutName" FontSize="20" FontWeight="SemiBold" TextWrapping="Wrap"/>
        <TextBlock x:Name="AboutVersion" Foreground="{Soft}"/>
      </StackPanel>
    </StackPanel>
    <TextBlock x:Name="AboutDescription" TextWrapping="Wrap" Margin="0,14,0,0"/>
    <TextBlock x:Name="AboutData" TextWrapping="Wrap" Margin="0,10,0,0" Foreground="{Soft}"/>
    <TextBlock Margin="0,10,0,0"><Hyperlink x:Name="AboutRepo" Foreground="{Accent}"><Run x:Name="AboutRepoText"/></Hyperlink></TextBlock>
    <TextBlock x:Name="AboutCopyright" Margin="0,4,0,0" Foreground="{Soft}"/>
    <TextBlock Margin="0,10,0,0" TextWrapping="Wrap" Foreground="{Soft}">Word is a trademark of Microsoft. Word isn't needed to make the sheets.</TextBlock>
    <Button x:Name="AboutClose" Content="Close" HorizontalAlignment="Right" MinWidth="80" Margin="0,16,0,0" IsDefault="True" IsCancel="True"/>
  </StackPanel>
</Window>
'@

function Show-About {
    param([Windows.Window]$Owner)
    $w = New-XamlWindow $script:AboutXaml $Owner
    $w.Title = "About $script:AppName"
    $w.FindName('AboutLogo').Source       = Get-AssetImage 'Puzzle-Maker.png'
    $w.FindName('AboutName').Text         = $script:AppName
    $w.FindName('AboutVersion').Text      = "Version $script:AppVersion"
    $w.FindName('AboutDescription').Text  = $script:Description
    $w.FindName('AboutData').Text         = "Settings and log: $script:DataDir"
    $w.FindName('AboutRepoText').Text     = $script:RepoUrl
    $w.FindName('AboutRepo').NavigateUri  = [Uri]$script:RepoUrl
    $w.FindName('AboutRepo').Add_RequestNavigate({ param($s, $e) Start-Process $e.Uri.AbsoluteUri; $e.Handled = $true })
    $w.FindName('AboutCopyright').Text    = "$script:Copyright  ·  MIT licence"
    $w.FindName('AboutClose').Add_Click({ [Windows.Window]::GetWindow($this).Close() })
    [void]$w.ShowDialog()
}
#endregion ABOUT-BOX

# ---------------------------------------------------------------------------
#  Help
# ---------------------------------------------------------------------------
$script:HelpText = @'
=== Getting started
## What it does
Puzzle Maker makes three kinds of puzzle to print and hand out: word searches, dingbats and anagrams. Each one prints straight from the app, or saves as two Word files, the puzzle and its answers, in a folder of its own. Word isn't needed to make them.
## Save, Word and print
- Save keeps the puzzle in My puzzles, so you can open it again and change it (Ctrl+S).
- Save to Word makes "<title>.docx" and "<title> - Answers.docx" in a folder named after the puzzle, inside the folder you choose the first time (Settings changes it).
- Print (Ctrl+P) prints the puzzle, the answers or both on your printer. Puzzle and Answers above the page show what will print.
## My puzzles
Every puzzle you've saved, newest first. Search with the box at the top; Open (or double-click) puts it back in its own tab; Delete sends it to the Recycle Bin. Open the sheets folder opens the folder your Word sheets are saved in.

=== Word search
## Making a word search
1. Type a title and your words, one per line (spaces, hyphens and accents are fine: ICE CREAM goes in the grid as ICECREAM), or pick one of the 59 ready-made lists (A to Z: open the list and type a letter to jump to it) and press Load.
2. Choose the grid size (8 x 8 up to 20 x 20) and how hard it is.
3. Press Make it.
## How hard
- Easy: words go across and down.
- Medium: across, down and backwards too.
- Hard: every way, diagonals included.
## Words that don't fit
Any word that's longer than the grid, or that wouldn't fit, is listed under the buttons and left off the sheet; a bigger grid or fewer words fixes it. Shuffle again lays the same words out a new way. Answers shows where every word is.

=== Dingbats
## Dingbats
A dingbat is a word picture: HEAD written over HEELS is head over heels.
- Pick from the bank on the left (search it by answer or word, or type Christmas for the Christmas ones; double-click or Add to puzzle, or Random 12 for a ready-made set), then put them in order with the arrows.
- Clear all takes every dingbat out of the puzzle (it asks first).
## Make your own
Pick a layout (stacked, over a line, backwards, repeated, big and small, inside another word, upside down, diagonal, going up, going down, spaced out, crossed out, in a box or in a mirror), type the words and the answer, and press Add to puzzle.
- Keep in my bank saves it for next time; Remove from my bank takes away one of yours (the ready-made ones stay).
- For Inside another word, the first box goes in the middle of the second; put a / in the second to say exactly where (LA/W).

=== Anagrams
## Anagrams
Type the answers, one per line. To give a hint, put it after a colon:  Paris: capital of France. Or load one of the 37 ready-made lists.
- Press Scramble: every answer comes out jumbled and never as itself. Scramble again jumbles them a new way.
- Keep the spaces between words keeps multi-word answers in words (ICE CREAM might be ECI MARCE); untick it to run the letters together.
- Show how many letters adds (3, 5) after each one.

=== More
## Settings and look
Settings has the folder for Word sheets, the paper size (A4 or US Letter) and the look: Light, Dark or the same as Windows (used from the next start). Settings stays open after Save.
## Where your puzzles are kept
On this PC in %APPDATA%\Puzzle Maker: settings.json, your saved puzzles (the puzzles folder), your own dingbats (my-dingbats.json) and a log. About shows the full path. Nothing is sent anywhere.
'@

function Show-Help {
    <# Help, one page per topic (buttons along the top). -Topic opens a page, such as More. #>
    param([string]$Topic = 'Getting started', $Owner = $script:Window)
    $x = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="1100" Height="880" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="14.5" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <DockPanel Margin="24,18,24,16">
    <WrapPanel x:Name="HelpTabs" DockPanel.Dock="Top" Margin="0,0,0,14"/>
    <Button x:Name="HelpClose" DockPanel.Dock="Bottom" Content="Close" HorizontalAlignment="Right" MinWidth="80" Margin="0,14,0,0" IsCancel="True" IsDefault="True"/>
    <Border BorderBrush="{Line}" BorderThickness="0,1,0,0" Padding="0,10,0,0">
      <ScrollViewer x:Name="HelpScroll" VerticalScrollBarVisibility="Auto"><StackPanel x:Name="HelpHost" Margin="0,0,14,0" MaxWidth="880" HorizontalAlignment="Left"/></ScrollViewer>
    </Border>
  </DockPanel>
</Window>
'@
    $w = New-XamlWindow $x $Owner
    $w.Title = "$script:AppName Help"
    $pages = [ordered]@{}
    $name = ''
    foreach ($line in ($script:HelpText -split "`r?`n")) {
        if ($line -match '^=== (.+)$') { $name = $Matches[1]; $pages[$name] = New-Object System.Collections.Generic.List[string]; continue }
        if ($name) { $pages[$name].Add($line) }
    }
    $state = @{ Window = $w; Pages = $pages; Host = $w.FindName('HelpHost'); Scroll = $w.FindName('HelpScroll'); Tabs = $w.FindName('HelpTabs'); Buttons = @{} }
    $state.Show = {
        param($st, [string]$Page)
        $hostPanel = $st.Host
        $hostPanel.Children.Clear()
        foreach ($k in $st.Buttons.Keys) {
            $b = $st.Buttons[$k]
            if ($k -eq $Page) { $b.Style = $st.Window.FindResource('Accent') } else { $b.ClearValue([Windows.FrameworkElement]::StyleProperty) }
        }
        $title = New-Object Windows.Controls.TextBlock
        $title.Text = $Page; $title.FontSize = 22; $title.FontWeight = 'SemiBold'; $title.Margin = '0,0,0,4'
        [void]$hostPanel.Children.Add($title)
        foreach ($line in $st.Pages[$Page]) {
            if (-not $line.Trim()) { continue }
            $tb = New-Object Windows.Controls.TextBlock
            $tb.TextWrapping = 'Wrap'; $tb.LineHeight = 22
            if ($line -match '^## (.+)$') {
                $tb.Text = $Matches[1]; $tb.FontWeight = 'SemiBold'; $tb.FontSize = 16; $tb.Foreground = Get-Brush 'Accent'; $tb.Margin = '0,16,0,6'
                [void]$hostPanel.Children.Add($tb); continue
            }
            $mark = ''
            if ($line -match '^(\d+)\. (.+)$') { $mark = "$($Matches[1])."; $line = $Matches[2] }
            elseif ($line -match '^- (.+)$') { $mark = [string][char]0x2022; $line = $Matches[1] }
            if ($mark) {
                $row = New-Object Windows.Controls.DockPanel
                $row.Margin = '6,2,0,4'
                $m = New-Object Windows.Controls.TextBlock
                $m.Text = $mark; $m.Width = 26; $m.Foreground = Get-Brush 'Accent'; $m.FontWeight = 'SemiBold'; $m.LineHeight = 22
                [Windows.Controls.DockPanel]::SetDock($m, 'Left')
                $tb.Text = $line
                [void]$row.Children.Add($m); [void]$row.Children.Add($tb)
                [void]$hostPanel.Children.Add($row); continue
            }
            $tb.Text = $line; $tb.Margin = '0,0,0,6'
            [void]$hostPanel.Children.Add($tb)
        }
        $st.Scroll.ScrollToTop()
    }
    foreach ($p in $pages.Keys) {
        $b = New-Object Windows.Controls.Button
        $b.Content = $p; $b.Margin = '0,0,8,8'; $b.MinWidth = 90; $b.Tag = @{ St = $state; Page = $p }
        $b.Add_Click({ & $this.Tag.St.Show $this.Tag.St $this.Tag.Page })
        $state.Buttons[$p] = $b
        [void]$state.Tabs.Children.Add($b)
    }
    if (-not $pages.Contains($Topic)) { $Topic = @($pages.Keys)[0] }
    & $state.Show $state $Topic
    $w.FindName('HelpClose').Add_Click({ [Windows.Window]::GetWindow($this).Close() })
    [void]$w.ShowDialog()
}

# More shared styles for this app: tabs, a type-in box of many lines with its own Clear button,
# and the Puzzle / Answers switch above the page.
$script:Styles += @'
    <Style TargetType="TabControl">
      <Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Padding" Value="0"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TabControl">
        <DockPanel>
          <Border DockPanel.Dock="Top" Background="{Card}" BorderBrush="{Line}" BorderThickness="0,0,0,1" Padding="18,0">
            <StackPanel Orientation="Horizontal" IsItemsHost="True"/>
          </Border>
          <ContentPresenter ContentSource="SelectedContent"/>
        </DockPanel>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="TabItem">
      <Setter Property="Foreground" Value="{Soft}"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FontSize" Value="15"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TabItem">
        <Border x:Name="B" Background="Transparent" BorderBrush="Transparent" BorderThickness="0,0,0,3" Padding="16,10,16,8" Margin="0,0,4,0">
          <ContentPresenter ContentSource="Header"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsSelected" Value="True">
            <Setter TargetName="B" Property="BorderBrush" Value="{Accent}"/><Setter Property="Foreground" Value="{Ink}"/><Setter Property="FontWeight" Value="SemiBold"/>
          </Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="ClearArea" TargetType="TextBox" BasedOn="{StaticResource ClearBox}">
      <Setter Property="Height" Value="NaN"/><Setter Property="Padding" Value="8,6,30,6"/><Setter Property="VerticalContentAlignment" Value="Top"/>
      <Setter Property="AcceptsReturn" Value="True"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
    </Style>
    <Style x:Key="Switch" TargetType="RadioButton">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Cursor" Value="Hand"/><Setter Property="Margin" Value="0"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
        <Border x:Name="B" Background="{Card}" BorderBrush="{Line}" BorderThickness="1" Padding="16,6" CornerRadius="{TemplateBinding Tag}">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsChecked" Value="True">
            <Setter TargetName="B" Property="Background" Value="{Accent}"/><Setter TargetName="B" Property="BorderBrush" Value="{Accent}"/><Setter Property="Foreground" Value="{AccentInk}"/>
          </Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
'@

#region LISTS
# ---------------------------------------------------------------------------
#  Ready-made lists: words for word searches, answers (with hints) for anagrams,
#  and the dingbat bank.
# ---------------------------------------------------------------------------
$script:WordLists = [ordered]@{
    'Christmas'   = 'ANGEL BAUBLE CANDLE CAROL CHIMNEY CRACKER ELF FAIRY_LIGHTS FROSTY GIFT HOLLY ICICLE IVY MINCE_PIE MISTLETOE NATIVITY ORNAMENT PRESENTS PUDDING REINDEER RUDOLPH SANTA SLEIGH SNOWMAN STOCKING TINSEL TURKEY WREATH'
    'Animals'     = 'BADGER BEAR CAMEL CHEETAH DOLPHIN ELEPHANT GIRAFFE GORILLA HEDGEHOG HIPPO KANGAROO KOALA LEOPARD LION MEERKAT MONKEY OTTER PANDA PENGUIN RABBIT RHINO SQUIRREL TIGER WALRUS ZEBRA'
    'Football'    = 'CORNER CROSSBAR DEFENDER DERBY DRIBBLE EXTRA_TIME FIXTURE FOUL FREE_KICK GOAL GOALKEEPER HAT_TRICK HEADER KICK_OFF LEAGUE MANAGER MIDFIELD OFFSIDE PENALTY PITCH REFEREE RED_CARD SCARF STRIKER SUBSTITUTE TACKLE TERRACE WHISTLE'
    'Food'        = 'APPLE BACON BISCUIT BREAD BUTTER CARROT CHEESE CHIPS CRUMPET CURRY CUSTARD DOUGHNUT GRAVY HONEY JELLY LASAGNE MUFFIN NOODLES OMELETTE PANCAKE PASTA PIZZA SAUSAGE SCONE SOUP TOAST TRIFLE YOGHURT'
    'Countries'   = 'ARGENTINA AUSTRALIA BRAZIL CANADA CHILE CHINA DENMARK EGYPT ENGLAND FRANCE GERMANY GREECE ICELAND INDIA IRELAND ITALY JAPAN KENYA MEXICO NORWAY PERU POLAND PORTUGAL SCOTLAND SPAIN SWEDEN TURKEY WALES'
    '80s Music'   = 'ADAM_ANT BANANARAMA BOY_GEORGE CULTURE_CLUB DEPECHE_MODE DURAN_DURAN EURYTHMICS HUMAN_LEAGUE KIM_WILDE MADNESS MADONNA NEW_ORDER PET_SHOP_BOYS PRINCE SIMPLE_MINDS SOFT_CELL SPANDAU_BALLET TEARS_FOR_FEARS THE_CURE WHAM YAZOO'
    'Space'       = 'ALIEN ASTEROID ASTRONAUT COMET CRATER ECLIPSE GALAXY GRAVITY JUPITER LAUNCH MARS MERCURY METEOR MOON NEBULA NEPTUNE ORBIT PLANET ROCKET SATELLITE SATURN SOLAR STAR SUN TELESCOPE URANUS VENUS'
    'Seaside'     = 'ARCADE BEACH BEACH_HUT BUCKET CANDYFLOSS CRAB DECKCHAIR DONKEY FISH_AND_CHIPS ICE_CREAM LIFEGUARD LIGHTHOUSE PEBBLES PIER PROMENADE ROCK_POOL SANDCASTLE SEAGULL SEASHELL SPADE SUNHAT SUNSCREEN SURF TIDE TOWEL WAVES WINDBREAK'
    'Garden'      = 'BENCH BLOSSOM BULB COMPOST DAFFODIL DAISY FENCE GNOME GREENHOUSE HEDGE HOSE LAWN MOWER PATIO POND RAKE ROSE SEEDS SHED SPADE TROWEL TULIP WATERING_CAN WEEDS WHEELBARROW WORM'
    'Weather'     = 'BLIZZARD BREEZE CLOUD DRIZZLE DROUGHT FOG FORECAST FROST GALE HAIL HEATWAVE HUMID HURRICANE LIGHTNING MIST RAINBOW SHOWER SLEET SNOW STORM SUNSHINE THUNDER TORNADO WIND'
    'Colours'     = 'AMBER BEIGE BLACK BLUE BROWN CRIMSON CYAN EMERALD GOLD GREEN GREY INDIGO LAVENDER LILAC MAGENTA MAROON NAVY ORANGE PINK PURPLE RED SCARLET SILVER TEAL TURQUOISE VIOLET WHITE YELLOW'
    'Sports'      = 'ARCHERY ATHLETICS BADMINTON BASEBALL BOWLS BOXING CRICKET CYCLING DARTS DIVING FENCING GOLF GYMNASTICS HOCKEY JUDO KARATE NETBALL ROWING RUGBY SAILING SKIING SNOOKER SQUASH SWIMMING TENNIS'
    'Easter'      = 'BASKET BONNET BUNNY CHICK CHOCOLATE DAFFODIL EASTER_EGG EGG_HUNT HOT_CROSS_BUN LAMB LILY MARCH_HARE NEST SIMNEL_CAKE SPRING TULIP'
    'Halloween'            = 'BAT BLACK_CAT BROOMSTICK CAULDRON COBWEB COSTUME CREEPY FANG GHOST GHOUL GRAVEYARD HAUNTED MASK MONSTER MOON MUMMY OWL POTION PUMPKIN SKELETON SPIDER SPELL SWEETS TRICK_OR_TREAT VAMPIRE WEREWOLF WITCH ZOMBIE'
    'Bonfire Night'        = 'BONFIRE BANGER CATHERINE_WHEEL FIREWORKS FLAME GUY_FAWKES GUNPOWDER HOT_DOG JACKET_POTATO NOVEMBER PARKIN ROCKET SMOKE SPARKLER TOFFEE_APPLE WOOLLY_HAT'
    'Birds'                = 'BLACKBIRD BLUE_TIT BUZZARD CROW CUCKOO DUCK EAGLE FALCON FINCH GOOSE HERON KESTREL KINGFISHER MAGPIE NIGHTINGALE OWL PARROT PEACOCK PELICAN PIGEON PUFFIN ROBIN SPARROW STARLING SWALLOW SWAN THRUSH WOODPECKER WREN'
    'Minibeasts'           = 'ANT APHID BEE BEETLE BUTTERFLY CATERPILLAR CENTIPEDE CRICKET DRAGONFLY EARWIG FLEA FLY GNAT GRASSHOPPER HORNET LADYBIRD MAYFLY MILLIPEDE MOSQUITO MOTH SLUG SNAIL SPIDER STICK_INSECT WASP WOODLOUSE WORM'
    'Trees'                = 'ALDER APPLE ASH BEECH BIRCH CEDAR CHERRY CHESTNUT CYPRESS ELM FIR HAWTHORN HAZEL HOLLY LARCH LIME MAGNOLIA MAPLE OAK PALM PINE PLANE POPLAR REDWOOD ROWAN SPRUCE SYCAMORE WILLOW YEW'
    'Flowers'              = 'BLUEBELL BUTTERCUP CARNATION CROCUS DAFFODIL DAHLIA DAISY FOXGLOVE FREESIA GERANIUM HYACINTH IRIS LAVENDER LILY LUPIN MARIGOLD ORCHID PANSY PEONY POPPY PRIMROSE ROSE SNOWDROP SUNFLOWER SWEET_PEA TULIP VIOLET'
    'Fruit'                = 'APPLE APRICOT AVOCADO BANANA BLACKBERRY BLUEBERRY CHERRY COCONUT DAMSON FIG GOOSEBERRY GRAPE GRAPEFRUIT KIWI LEMON LIME LYCHEE MANGO MELON NECTARINE ORANGE PAPAYA PEACH PEAR PINEAPPLE PLUM RASPBERRY RHUBARB STRAWBERRY'
    'Vegetables'           = 'ASPARAGUS AUBERGINE BEETROOT BROCCOLI CABBAGE CARROT CAULIFLOWER CELERY COURGETTE CUCUMBER GARLIC KALE LEEK LETTUCE MUSHROOM ONION PARSNIP PEAS PEPPER POTATO PUMPKIN RADISH SPINACH SPROUTS SWEDE SWEETCORN TURNIP'
    'Cakes and puddings'   = 'BAKEWELL_TART BATTENBERG BROWNIE CHEESECAKE CRUMBLE CUPCAKE CUSTARD DOUGHNUT ECLAIR FLAPJACK FRUIT_CAKE GINGERBREAD JAM_ROLY_POLY MERINGUE MUFFIN PAVLOVA RICE_PUDDING ROCK_CAKE SCONE SPONGE SPOTTED_DICK SWISS_ROLL TRIFLE'
    'In the kitchen'       = 'APRON BLENDER BOWL COLANDER CUPBOARD FORK FRIDGE FREEZER FRYING_PAN GRATER HOB JUG KETTLE KNIFE LADLE MICROWAVE MUG OVEN PLATE ROLLING_PIN SAUCEPAN SIEVE SINK SPATULA SPOON TEAPOT TIN_OPENER TOASTER WHISK'
    'The body'             = 'ANKLE ARM BRAIN CHEEK CHIN EAR ELBOW EYEBROW FINGER FOOT HAND HEART HEEL HIP KNEE KNUCKLE LIVER LUNGS MOUTH NECK NOSE SHIN SHOULDER SKIN SPINE STOMACH THUMB TOE TONGUE WRIST'
    'Transport'            = 'AEROPLANE AMBULANCE BICYCLE BOAT BUS CANOE CAR CARAVAN COACH FERRY FIRE_ENGINE HELICOPTER HOVERCRAFT LORRY MINIBUS MOTORBIKE ROCKET SCOOTER SHIP SUBMARINE TAXI TRACTOR TRAIN TRAM TRUCK UNDERGROUND VAN YACHT'
    'On the farm'          = 'BARN BULL CALF CHICKEN COCKEREL COW DONKEY DUCK FARMER FIELD GOAT GOOSE HAY HEN HORSE LAMB MUD PIG PIGLET PLOUGH PONY SCARECROW SHEEP SHEEPDOG STABLE STRAW TRACTOR TURKEY'
    'Pets'                 = 'BUDGIE CANARY CAT CHINCHILLA DOG FERRET GERBIL GOLDFISH GUINEA_PIG HAMSTER KITTEN LIZARD MOUSE PARROT PONY PUPPY RABBIT RAT SNAKE STICK_INSECT TERRAPIN TORTOISE'
    'Dog breeds'           = 'BEAGLE BORDER_COLLIE BOXER BULLDOG CHIHUAHUA COCKER_SPANIEL CORGI DACHSHUND DALMATIAN GREAT_DANE GREYHOUND HUSKY JACK_RUSSELL LABRADOR POODLE PUG ROTTWEILER SAINT_BERNARD SCHNAUZER SPANIEL WHIPPET'
    'Under the sea'        = 'ANEMONE CORAL CRAB DOLPHIN EEL JELLYFISH LOBSTER MANTA_RAY OCTOPUS OYSTER PLANKTON PRAWN SEAHORSE SEAL SEAWEED SHARK SHIPWRECK SHRIMP SQUID STARFISH STINGRAY TREASURE TURTLE URCHIN WHALE'
    'Dinosaurs'            = 'ALLOSAURUS ANKYLOSAURUS BRACHIOSAURUS DIPLODOCUS FOSSIL IGUANODON JURASSIC MEGALOSAURUS PTERODACTYL RAPTOR SKELETON SPINOSAURUS STEGOSAURUS TRIASSIC TRICERATOPS TYRANNOSAURUS VELOCIRAPTOR'
    'Musical instruments'  = 'BAGPIPES BANJO BASSOON BUGLE CASTANETS CELLO CLARINET CORNET CYMBALS DRUMS FLUTE GUITAR HARMONICA HARP KAZOO MANDOLIN OBOE ORGAN PIANO PICCOLO RECORDER SAXOPHONE TAMBOURINE TRIANGLE TROMBONE TRUMPET TUBA UKULELE VIOLIN XYLOPHONE'
    'Clothes'              = 'BLOUSE BOOTS CARDIGAN COAT DRESS DUNGAREES GLOVES HAT HOODIE JACKET JEANS JUMPER LEGGINGS PYJAMAS SANDALS SCARF SHIRT SHORTS SKIRT SLIPPERS SOCKS SUIT SWEATSHIRT TIE TIGHTS TRAINERS TROUSERS WAISTCOAT'
    'Rivers of Britain'    = 'AVON CLYDE DEE DERWENT EXE HUMBER IRWELL MERSEY OUSE SEVERN SPEY TAMAR TAY TEES TEST THAMES TRENT TWEED TYNE USK WEAR WYE'
    'UK cities'            = 'ABERDEEN BATH BELFAST BIRMINGHAM BRIGHTON BRISTOL CAMBRIDGE CARDIFF CHESTER COVENTRY DERBY DURHAM EDINBURGH EXETER GLASGOW LEEDS LEICESTER LIVERPOOL LONDON MANCHESTER NEWCASTLE NORWICH OXFORD SHEFFIELD SWANSEA YORK'
    'UK counties'          = 'CORNWALL CUMBRIA DERBYSHIRE DEVON DORSET DURHAM ESSEX FIFE GWYNEDD HAMPSHIRE KENT LANCASHIRE LINCOLNSHIRE NORFOLK NORTHUMBERLAND OXFORDSHIRE POWYS RUTLAND SHROPSHIRE SOMERSET STAFFORDSHIRE SUFFOLK SURREY SUSSEX WILTSHIRE YORKSHIRE'
    'Mountains'            = 'ALPS ANDES BEN_NEVIS BLENCATHRA CAIRNGORMS EVEREST FUJI HELVELLYN HIMALAYAS KILIMANJARO MATTERHORN MONT_BLANC OLYMPUS PENNINES ROCKIES SCAFELL_PIKE SKIDDAW SNOWDON VESUVIUS'
    '60s Music'            = 'BEATLES BEACH_BOYS CILLA DUSTY ELVIS HOLLIES KINKS LULU MERSEYBEAT MONKEES MOTOWN ROLLING_STONES SEARCHERS SHADOWS SUPREMES THE_ANIMALS THE_WHO TOM_JONES TWIST TROGGS'
    '70s Music'            = 'ABBA BAY_CITY_ROLLERS BLONDIE BONEY_M BOWIE CARPENTERS DISCO ELO EAGLES GLAM HOT_CHOCOLATE KISS MUD PUNK QUEEN ROXY_MUSIC SLADE SMOKIE SWEET THE_JAM T_REX WINGS WIZZARD'
    '90s Music'            = 'ALL_SAINTS BLUR BOYZONE BRITPOP GARBAGE JAMIROQUAI OASIS PULP RAVE SPICE_GIRLS STEPS SUEDE SUPERGRASS TAKE_THAT TEXAS THE_VERVE WESTLIFE'
    'Summer holidays'      = 'BARBECUE CAMPING CARAVAN FLIP_FLOPS HOLIDAY ICE_LOLLY PADDLING_POOL PASSPORT PICNIC SANDALS SHORTS SUITCASE SUNCREAM SUNGLASSES SUNHAT SWIMSUIT TENT'
    'Autumn'               = 'ACORN APPLES BONFIRE CHESTNUT CONKER CRISP FOG GOLDEN HARVEST HEDGEHOG LEAVES MIST MUSHROOM OCTOBER PUMPKIN RAKE SCARF SEPTEMBER SQUIRREL WELLIES'
    'Winter'               = 'BLIZZARD BOOTS CHILLY COCOA FIRESIDE FROST GLOVES ICE ICICLE IGLOO JANUARY MITTENS PENGUIN SCARF SLEDGE SNOWBALL SNOWFLAKE SNOWMAN THERMAL WOOLLY'
    'Board games'          = 'BACKGAMMON BINGO BISHOP CARDS CHECKMATE CHESS COUNTER DICE DOMINOES DRAUGHTS JIGSAW KING KNIGHT LUDO PAWN QUEEN ROOK SOLITAIRE SPINNER'
    'Pirates'              = 'ANCHOR BOOTY CANNON CAPTAIN CHEST COMPASS CROWS_NEST CUTLASS DOUBLOON EYEPATCH FLAG GALLEON GOLD HOOK ISLAND JOLLY_ROGER MAP MATEY PARROT PLANK RUM SAIL SHIP SKULL SWORD TREASURE'
    'Fairy tales'          = 'BEANSTALK CASTLE CINDERELLA DRAGON DWARF ELF FAIRY FROG GIANT GINGERBREAD GLASS_SLIPPER GOBLIN KING KNIGHT MAGIC MIRROR PRINCE PRINCESS PUMPKIN QUEEN RAPUNZEL SPELL TOWER TROLL WAND WITCH WOLF'
    'Pantomime'            = 'ALADDIN BEANSTALK BUTTONS CINDERELLA DAME DICK_WHITTINGTON FAIRY_GODMOTHER GENIE GOLDILOCKS BEHIND_YOU HERO OH_NO_IT_ISNT PANTO PRINCE_CHARMING SLAPSTICK SNOW_WHITE UGLY_SISTERS VILLAIN WIDOW_TWANKEY'
    'Nursery rhymes'       = 'BAA_BAA BO_PEEP CANDLESTICK CROOKED_MAN CURDS_AND_WHEY DIDDLE GRAND_OLD_DUKE HUMPTY_DUMPTY JACK_AND_JILL KING_COLE LITTLE_BOY_BLUE MISS_MUFFET MUFFIN_MAN PUSSY_CAT SPIDER TWINKLE WEE_WILLIE'
    'Sweets and chocolate' = 'BONBON BUTTERSCOTCH CANDYFLOSS CARAMEL CHEWS FUDGE GOBSTOPPER GUMDROP HUMBUG JELLY_BABIES LIQUORICE LOLLIPOP MARSHMALLOW MINT NOUGAT PEAR_DROPS PRALINE ROCK SHERBET TOFFEE TRUFFLE'
    'Breakfast'            = 'BACON BAKED_BEANS BLACK_PUDDING CEREAL COFFEE CORNFLAKES CROISSANT EGGS GRANOLA HASH_BROWN HONEY JAM KIPPERS MARMALADE MUESLI MUSHROOMS ORANGE_JUICE PORRIDGE SAUSAGE TEA TOAST TOMATO YOGHURT'
    'Cheeses'              = 'BRIE CAMEMBERT CHEDDAR CHESHIRE GLOUCESTER EDAM EMMENTAL FETA GORGONZOLA GOUDA GRUYERE HALLOUMI LANCASHIRE MASCARPONE MOZZARELLA PARMESAN RED_LEICESTER RICOTTA ROQUEFORT STILTON WENSLEYDALE'
    'Fish and chip shop'   = 'BATTER CHIPS COD CURRY_SAUCE FISHCAKE FRITTER GRAVY HADDOCK KETCHUP MUSHY_PEAS PICKLED_EGG PLAICE SALT SAUSAGE SAVELOY SCAMPI SCRAPS SPAM VINEGAR WRAPPED'
    'Shapes'               = 'CIRCLE CONE CRESCENT CUBE CUBOID CYLINDER DIAMOND HEART HEXAGON KITE OCTAGON OVAL PENTAGON PRISM PYRAMID RECTANGLE RHOMBUS SPHERE SQUARE STAR TRAPEZIUM TRIANGLE'
    'Tools'                = 'ALLEN_KEY AXE CHISEL CLAMP DRILL FILE HACKSAW HAMMER JIGSAW LADDER LEVEL MALLET NAILS PLANE PLIERS RASP SANDPAPER SAW SCREWDRIVER SCREWS SPANNER TAPE_MEASURE VICE WRENCH'
    'Computers'            = 'BROWSER CABLE CHARGER CURSOR DESKTOP DOWNLOAD EMAIL FOLDER INTERNET KEYBOARD LAPTOP MEMORY MODEM MONITOR MOUSE PASSWORD PRINTER ROUTER SCREEN SOFTWARE SPEAKER TABLET UPDATE USB WEBCAM WIFI'
    'Kings and queens'     = 'ALFRED ANNE CANUTE CHARLES EDWARD ELIZABETH GEORGE HAROLD HENRY JAMES JOHN MARY MATILDA RICHARD STEPHEN VICTORIA WILLIAM CROWN THRONE SCEPTRE CORONATION'
    'Birthdays'            = 'BALLOONS BANNER CAKE CANDLES CARD CELEBRATE CONFETTI DISCO GAMES GIFT GUESTS INVITATION JELLY PARCEL PARTY PARTY_BAG PRESENT SING SURPRISE WISH'
    'Weddings'             = 'AISLE BEST_MAN BOUQUET BRIDE BRIDESMAID CAKE CHURCH CONFETTI DRESS FIRST_DANCE GROOM HONEYMOON RECEPTION RINGS SPEECH TOAST VEIL VOWS'
    'Doctor Who'           = 'CYBERMEN DALEK DAVROS GALLIFREY JUDOON K_NINE MASTER OOD REGENERATE RIVER_SONG SILURIAN SONIC SONTARAN TARDIS TIME_LORD UNIT WEEPING_ANGEL ZYGON'
    'Olympic sports'       = 'ARCHERY ATHLETICS BADMINTON BOXING CANOEING CYCLING DIVING EQUESTRIAN FENCING GYMNASTICS HANDBALL HOCKEY JUDO MARATHON ROWING SAILING SHOOTING SWIMMING TAEKWONDO TRIATHLON VOLLEYBALL WEIGHTLIFTING WRESTLING'
}

$script:AnagramLists = [ordered]@{
    'Countries'      = 'France: Europe|Germany: Europe|Norway: Europe|Portugal: Europe|Brazil: South America|Peru: South America|Canada: North America|Mexico: North America|Egypt: Africa|Kenya: Africa|Japan: Asia|India: Asia|Australia: Oceania|New Zealand: Oceania|Iceland: Europe'
    'Capital cities' = 'Paris: France|Madrid: Spain|Rome: Italy|Berlin: Germany|Lisbon: Portugal|Athens: Greece|Dublin: Ireland|Cardiff: Wales|Edinburgh: Scotland|Oslo: Norway|Cairo: Egypt|Tokyo: Japan|Ottawa: Canada|Canberra: Australia|Lima: Peru'
    'Animals'        = 'Elephant|Giraffe|Kangaroo|Penguin|Hedgehog|Squirrel|Leopard|Dolphin|Gorilla|Cheetah|Badger|Walrus|Otter|Meerkat|Polar bear'
    'Fruit and veg'  = 'Banana: fruit|Cherry: fruit|Lemon: fruit|Mango: fruit|Orange: fruit|Peach: fruit|Pineapple: fruit|Strawberry: fruit|Broccoli: vegetable|Carrot: vegetable|Cabbage: vegetable|Parsnip: vegetable|Potato: vegetable|Sweetcorn: vegetable|Brussels sprout: vegetable'
    'Christmas'      = 'Reindeer|Snowman|Tinsel|Mistletoe|Stocking|Cracker|Mince pie|Christmas tree|Sleigh|Turkey|Pudding|Carol|Bauble|Holly|Wreath'
    'Birds'          = 'Robin|Sparrow|Starling|Blackbird|Magpie|Pigeon|Seagull|Swallow|Owl|Eagle|Falcon|Kingfisher|Puffin|Penguin|Woodpecker'
    'Jobs'           = 'Teacher|Doctor|Nurse|Plumber|Baker|Butcher|Farmer|Pilot|Dentist|Electrician|Firefighter|Postman|Gardener|Chef|Hairdresser'
    'Sports'         = 'Football|Cricket|Tennis|Rugby|Snooker|Darts|Golf|Hockey|Netball|Swimming|Cycling|Boxing|Archery|Badminton|Table tennis'
    'Mixed bag'      = 'Teapot: in the kitchen|Umbrella: for the rain|Bicycle: two wheels|Lighthouse: by the sea|Pyjamas: for bed|Library: full of books|Snowflake: winter|Sandwich: lunch|Rainbow: after the rain|Carrot: for a snowman''s nose'
    'UK cities'            = 'Manchester: England|Liverpool: England|Birmingham: England|Leeds: England|Bristol: England|Sheffield: England|Newcastle: England|Norwich: England|Oxford: England|Cambridge: England|York: England|Glasgow: Scotland|Aberdeen: Scotland|Swansea: Wales|Belfast: Northern Ireland'
    'Football clubs'       = 'Arsenal: London|Chelsea: London|Tottenham: London|Liverpool: Merseyside|Everton: Merseyside|Bury: Lancashire|Burnley: Lancashire|Blackburn: Lancashire|Sunderland: North East|Middlesbrough: North East|Southampton: South coast|Brighton: South coast|Ipswich: East Anglia|Norwich: East Anglia|Celtic: Glasgow'
    'Flowers'              = 'Daffodil|Tulip|Bluebell|Snowdrop|Sunflower|Primrose|Lavender|Carnation|Marigold|Poppy|Orchid|Daisy|Foxglove|Buttercup|Sweet pea'
    'Trees'                = 'Oak|Willow|Sycamore|Chestnut|Beech|Birch|Maple|Holly|Hawthorn|Rowan|Spruce|Cedar|Poplar|Larch|Magnolia'
    'Colours'              = 'Purple|Orange|Yellow|Scarlet|Crimson|Turquoise|Lavender|Maroon|Silver|Indigo|Magenta|Emerald|Violet|Navy blue|Lime green'
    'Food and drink'       = 'Sandwich: lunch|Spaghetti: pasta|Pancake: Shrove Tuesday|Crumpet: toasted|Sausage: banger|Lasagne: pasta|Omelette: eggs|Porridge: oats|Biscuit: with a cuppa|Lemonade: fizzy|Custard: on pudding|Trifle: pudding|Coffee: drink|Cheddar: cheese|Fish and chips: Friday tea'
    'The body'             = 'Shoulder|Elbow|Stomach|Finger|Thumb|Ankle|Knee|Wrist|Eyebrow|Tongue|Knuckle|Heart|Brain|Spine|Lungs'
    'Musical instruments'  = 'Guitar|Piano|Violin|Trumpet|Drums|Flute|Clarinet|Trombone|Saxophone|Harp|Cello|Recorder|Ukulele|Tuba|Bagpipes'
    'Weather'              = 'Thunder|Lightning|Rainbow|Drizzle|Blizzard|Hurricane|Tornado|Sunshine|Frost|Sleet|Breeze|Hailstones|Fog|Heatwave|Snowflake'
    'Halloween'            = 'Pumpkin|Witch|Ghost|Skeleton|Vampire|Zombie|Cauldron|Broomstick|Spider|Mummy|Werewolf|Bat|Black cat|Haunted house|Trick or treat'
    'Transport'            = 'Bicycle|Aeroplane|Helicopter|Submarine|Ambulance|Tractor|Motorbike|Scooter|Caravan|Ferry|Train|Lorry|Taxi|Tram|Hovercraft'
    'Planets and space'    = 'Mercury: planet|Venus: planet|Earth: planet|Mars: planet|Jupiter: planet|Saturn: planet|Uranus: planet|Neptune: planet|Comet: icy visitor|Galaxy: billions of stars|Astronaut: space traveller|Rocket: lift-off|Telescope: for stargazing|Moon: goes round the Earth|Meteor: shooting star'
    'In the kitchen'       = 'Kettle|Toaster|Teapot|Saucepan|Colander|Spatula|Whisk|Fridge|Freezer|Microwave|Ladle|Grater|Sieve|Rolling pin|Frying pan'
    'Clothes'              = 'Jumper|Trousers|Cardigan|Scarf|Gloves|Slippers|Pyjamas|Waistcoat|Jacket|Dressing gown|Wellies|Socks|Shorts|Blouse|Trainers'
    'Dog breeds'           = 'Labrador|Poodle|Beagle|Dalmatian|Greyhound|Spaniel|Bulldog|Boxer|Collie|Husky|Whippet|Terrier|Pug|Corgi|Dachshund'
    'Easter'               = 'Chocolate|Bunny|Basket|Bonnet|Daffodil|Chick|Lamb|Easter egg|Hot cross bun|Spring|Nest|Tulip|Egg hunt|Simnel cake|Blossom'
    'Seaside'              = 'Beach|Pier|Sandcastle|Seagull|Ice cream|Deckchair|Lighthouse|Promenade|Candyfloss|Bucket|Spade|Seashell|Rock pool|Donkey|Arcade'
    'Sweets'               = 'Toffee: chewy|Fudge: crumbly|Liquorice: black and chewy|Humbug: striped mint|Lollipop: on a stick|Marshmallow: toast it on a fire|Sherbet: fizzy powder|Gobstopper: lasts for ages|Candyfloss: at the fair|Jelly babies: sweets with heads|Nougat: chewy with nuts|Truffle: chocolate|Caramel: golden and sticky|Pear drops: boiled sweets|Butterscotch: buttery sweet'
    'Cheeses'              = 'Cheddar: Somerset|Stilton: blue|Wensleydale: Yorkshire|Brie: French|Camembert: French|Edam: Dutch|Gouda: Dutch|Feta: Greek|Halloumi: squeaky|Mozzarella: on pizza|Parmesan: on pasta|Red Leicester: orange|Cheshire: crumbly|Double Gloucester: rolled down a hill|Gorgonzola: Italian blue'
    'Kings and queens'     = 'Victoria: 63 years on the throne|Elizabeth: two queens|Henry: eight of them|Alfred: the Great|Richard: the Lionheart|William: the Conqueror|Edward: the Confessor|George: six of them|Charles: the third|Anne: last Stuart|Matilda: the Empress|Canute: and the waves|Harold: 1066|James: the first Stuart in England|Stephen: and the Anarchy'
    'Famous Britons'       = 'Shakespeare: playwright|Churchill: wartime prime minister|Newton: gravity|Darwin: evolution|Dickens: novelist|Nightingale: the lady with the lamp|Brunel: engineer|Austen: novelist|Turing: codebreaker|Attenborough: naturalist|Pankhurst: suffragette|Stephenson: the Rocket|Lennon: Beatle|Fleming: penicillin|Hawking: black holes'
    'Doctor Who'           = 'Tardis: bigger on the inside|Dalek: exterminate|Cyberman: delete|Gallifrey: home planet|Sonic screwdriver: handy tool|Time Lord: what the Doctor is|Davros: Dalek creator|Sontaran: potato-headed soldier|Weeping Angel: don''t blink|The Master: old enemy|Regeneration: a new face|Companion: travels with the Doctor|Silurian: lizard people|Ood: offers to help|Zygon: shape-changer'
    'Classic films'        = 'Casablanca: Bogart|Jaws: shark|Titanic: iceberg|Grease: Danny and Sandy|Rocky: boxer|Ghostbusters: who you gonna call|Gremlins: don''t feed after midnight|Chitty Chitty Bang Bang: flying car|Mary Poppins: nanny|The Italian Job: Minis|Star Wars: far, far away|Back to the Future: DeLorean|Toy Story: Woody and Buzz|Brief Encounter: railway station|Goldfinger: Bond'
    'TV soaps'             = 'EastEnders: Albert Square|Coronation Street: Weatherfield|Emmerdale: the Dales|Hollyoaks: Chester|Brookside: Liverpool close|Neighbours: Ramsay Street|Home and Away: Summer Bay|Crossroads: motel|Doctors: Letherbridge|Dallas: Southfork|Dynasty: Carringtons|Byker Grove: youth club|Casualty: Holby|The Archers: radio|Pobol y Cwm: Welsh'
    'British sitcoms'      = 'Only Fools and Horses: Peckham|Dad''s Army: Walmington-on-Sea|Fawlty Towers: Torquay hotel|Porridge: Slade Prison|Blackadder: cunning plan|Red Dwarf: mining ship|The Good Life: Surbiton|Open All Hours: corner shop|Steptoe and Son: rag and bone|Last of the Summer Wine: Holmfirth|Gavin and Stacey: Barry Island|The Royle Family: the sofa|Keeping Up Appearances: Bouquet|Hi-de-Hi: holiday camp|One Foot in the Grave: I don''t believe it'
    'Breakfast'            = 'Porridge|Cornflakes|Croissant|Marmalade|Toast|Bacon|Sausage|Black pudding|Baked beans|Kippers|Muesli|Yoghurt|Orange juice|Scrambled eggs|Hash brown'
    'Tools'                = 'Hammer|Screwdriver|Spanner|Chisel|Pliers|Hacksaw|Drill|Mallet|Sandpaper|Wrench|Ladder|Tape measure|Spirit level|Allen key|Paintbrush'
    'Nursery rhymes'       = 'Humpty Dumpty: sat on a wall|Jack and Jill: went up the hill|Little Bo Peep: lost her sheep|Miss Muffet: sat on a tuffet|Old King Cole: merry old soul|Baa Baa Black Sheep: three bags full|Hickory Dickory Dock: the mouse ran up|Twinkle Twinkle: little star|Hey Diddle Diddle: the cow jumped over|Little Boy Blue: come blow your horn|Mary Mary: quite contrary|Wee Willie Winkie: runs through the town|Pat-a-cake: baker''s man|The Muffin Man: Drury Lane|Incy Wincy Spider: up the spout'
}

# The dingbat layouts. Uses2: whether the second box means something.
$script:DingbatLayouts = [ordered]@{
    Plain      = @{ Name = 'Just the words';                    Uses2 = $false; Help = 'The words exactly as typed, like MIL1LION (one in a million).' }
    Stacked    = @{ Name = 'Stacked (one above the other)';     Uses2 = $true;  Help = 'Each line on its own: put / between lines (LINES/READING/LINES). The second box adds a line at the bottom.' }
    Over       = @{ Name = 'Over a line (top over bottom)';     Uses2 = $true;  Help = 'The first box over a line, the second under it: HEAD over HEELS. A / in the second starts a new line.' }
    Reversed   = @{ Name = 'Backwards';                         Uses2 = $false; Help = 'The letters written backwards: FIRE becomes ERIF (backfire).' }
    Repeated   = @{ Name = 'Repeated';                          Uses2 = $false; Help = 'The words written the number of Times: GIVE four times (forgive).' }
    BigSmall   = @{ Name = 'Big and small';                     Uses2 = $true;  Help = 'The first box in big letters, the second in small ones. Leave either empty.' }
    Inside     = @{ Name = 'Inside another word';                Uses2 = $true;  Help = 'The first box goes inside the second: INSIDE in JOB makes JINSIDEOB. Put a / in the second to say where (LA/W).' }
    UpsideDown = @{ Name = 'Upside down';                       Uses2 = $false; Help = 'The words turned upside down: CAKE (upside-down cake).' }
    Diagonal   = @{ Name = 'Diagonal (leaning)';                Uses2 = $false; Help = 'The words leaning over: TOWER (Leaning Tower of Pisa).' }
    GoingUp    = @{ Name = 'Going up (read bottom to top)';     Uses2 = $false; Help = 'One letter a line, from the bottom up: SUN (sunrise).' }
    GoingDown  = @{ Name = 'Going down (read top to bottom)';   Uses2 = $false; Help = 'One letter a line, from the top down: FALL (downfall).' }
    Spaced     = @{ Name = 'Spaced out';                        Uses2 = $false; Help = 'Gaps between the letters: O P E N (wide open).' }
    Crossed    = @{ Name = 'Crossed out';                       Uses2 = $false; Help = 'A line through the words: WORD (crossword).' }
    Box        = @{ Name = 'In a box';                          Uses2 = $true;  Help = 'The first box goes inside a box, the second outside it: JACK (jack in the box).' }
    Mirror     = @{ Name = 'In a mirror (flipped)';             Uses2 = $false; Help = 'The words flipped left to right, as in a mirror: IMAGE (mirror image).' }
}

# The bank: Layout | first words | second words | times | answer | group (optional, e.g. Christmas)
$script:DingbatBankText = @'
Over|HEAD|HEELS||Head over heels
Over|MIND|MATTER||Mind over matter
Over|STAND|I||I understand
Over|MAN|BOARD||Man overboard
Over|GROUND|FEET FEET FEET/FEET FEET FEET||Six feet underground
Over|ONCE|LIGHTLY||Once over lightly
Over|COVER|AGENT||Undercover agent
Over|ARREST|YOU'RE||You're under arrest
Over|WEATHER|FEELING||Feeling under the weather
Over|BRIDGE|WATER||Water under the bridge
Over|EGGS|EASY||Eggs over easy
Over|ALL|AGAIN||All over again
Over|LONG|WEAR||Long underwear
Over|ONCE|TIME||Once upon a time
Stacked|LINES/READING/LINES|||Reading between the lines
Reversed|FIRE|||Backfire
Reversed|TRACK|||Backtrack
Reversed|PEDAL|||Backpedal
Reversed|GLANCE|||Backward glance
Reversed|LOG|||Backlog
Plain|KCABBACK|||Back to back
Repeated|GIVE||4|Forgive (four give)
Repeated|SIDE||2|Side by side
Repeated|CYCLE||3|Tricycle
Repeated|HISTORY||3|History repeats itself
Repeated|TIME||2|Time after time
BigSmall|DEAL|||Big deal
BigSmall||talk||Small talk
BigSmall|BROTHER|||Big Brother
BigSmall||print||The small print
BigSmall||world||It's a small world
BigSmall|MOUTH|||Big mouth
Inside|INSIDE|JOB||Inside job
Inside|PAIN|NECK||Pain in the neck
Inside|FRIEND|NEED||A friend in need
Inside|FOOT|DOOR||Foot in the door
Inside|HOLE|ONE||Hole in one
Inside|FLY|OINTMENT||Fly in the ointment
Inside|HEAD|SAND||Head in the sand
Inside|PIE|SKY||Pie in the sky
Inside|MOTHER|LA/W||Mother-in-law
UpsideDown|CAKE|||Upside-down cake
UpsideDown|WORLD|||The world turned upside down
UpsideDown|CENTURY|||Turn of the century
Diagonal|TOWER|||Leaning Tower of Pisa
Diagonal|BALANCE|||Off balance
GoingUp|SUN|||Sunrise
GoingUp|STAIRS|||Upstairs
GoingUp|BOTTOMS|||Bottoms up
GoingUp|PRICES|||Rising prices
GoingDown|STAIRS|||Downstairs
GoingDown|FALL|||Downfall
GoingDown|POUR|||Downpour
GoingDown|TOWN|||Downtown
GoingDown|COUNT|||Countdown
GoingDown|SUN|||Sundown
Spaced|OPEN|||Wide open
Spaced|OUT|||Spaced out
Spaced|JOHNS|||Long johns
Crossed|WORD|||Crossword
Crossed|FINGERS|||Fingers crossed
Crossed|ROADS|||Crossroads
Crossed|HEART|||Cross my heart
Box|JACK|||Jack in the box
Box||THINK||Think outside the box
Box|MEAL|||Square meal
Plain|MIL1LION|||One in a million
Plain|XQQME|||Excuse me
Plain|NOON GOOD|||Good afternoon
Plain|DICE DICE|||Paradise (pair o' dice)
Plain|BAN ANA|||Banana split
Plain|SEC OND|||Split second
Plain|HE ART|||Broken heart
Plain|TEA 4 2|||Tea for two
Plain|GSGE|||Scrambled eggs
Plain|NIFGELES|||Mixed feelings
Plain|SO WE'RE UP|||We're in the soup
Plain|PLEASANT CCU|||Nice to see you
Inside|SYLVESTER|DR. / MARTENS||Puss in boots
Plain|BUV-1LL|||Abominable (a bomb in a bull)
Plain|NOW IN HERE|||In the middle of nowhere
UpsideDown|MARIAN|||Maiden over
Stacked|LAP/LAP/→ LAP ←|||The last lap
UpsideDown|PULL|||Pullover
Stacked|ROSE/DAFFODIL/TULIP/DAISY|||A bunch of flowers
Plain|GRA 12" VE|||One foot in the grave
Plain|___AGEMENT|||The invisible man
GoingDown|BUR|||Rub up the wrong way
Repeated|DUTCH||2|Double Dutch
Mirror|IMAGE|||Mirror image
Plain|ICE³|||Ice cube
Mirror|SCHOOL|||Back to school
Repeated|TROUBLE||2|Double trouble
Plain|REC ORD|||Broken record
Stacked|AID ←/AID/AID|||First aid
Plain|LI   NK|||Broken link
BigSmall|DR.|do||Dr Dolittle
Stacked|LEM/ADE|||Lemonade
Stacked|CUT/CUT  CUT|||A cut above the rest
Plain|PREIST|||A clerical error
Stacked|HIS/HAT|||A bit of this and a bit of that
Plain|WETHER|||A bad spell (under the weather)
Stacked|WHEEL/WHEEL/WHEEL/WHEEL|DRIVE||Four-wheel drive
Stacked|GIVE  GET/GIVE  GET/GIVE  GET/GIVE  GET|||Forgive and forget
Stacked|LITTLE/LITTLE/LATE/LATE|||Too little, too late
Repeated|BOB||2|Two bob
Repeated|POD||3|Tripod
Plain|ACRIML|||Criminal (a crim in AL)
Plain|POT00000000|||Potatoes (pot eight O's)
Plain|MATH THE|||The aftermath
Plain|LANG4UAGE|||Foreign language
Plain|O_ER_T_O_|||Painless operation
Inside|FORK|RO/AD||Fork in the road
Plain|0D0O0M0|||Dominoes
Stacked|ABCDEFGHJMO/PQRSTUVWXYZ|||Missing link
Reversed|SEATDRIVER|||Back-seat driver
Stacked|plans/plasn/plsna/plsna|||A change of plans
Stacked|COVER/COP|||Undercover cop
Plain|CCCCCCC|||The seven seas
Plain|LE / VEL|||Split level
Stacked|ABCDEFGHIJKLM/NOPQRSTVWXYZ|||Missing you
Plain|LU   CKY|||Lucky break
Plain|HE'S HIMSELF|||He's beside himself
Over|0|M.D./PH.D./B.SC.||Three degrees below zero
Stacked|KNEE/LIGHTS|||Neon lights
Plain|YOU JUST ME|||Just between you and me
Plain|PRO MISE|||Broken promise
Stacked|TO   CH/U|||You're out of touch
Stacked|1, 2, 3 ... 38/39, 40 LIFE|||Life begins at 40
Plain|UP 8|||Up before eight
GoingDown|OVATION|||Standing ovation
Over|STAND  TAKE  MINE  TAKING|I  YOU  2  MY||I understand you undertake to undermine my undertaking
BigSmall|DONKEY|→ donkey||Little donkey|Christmas
Stacked|HODRIVEME/XMAS  XMAS/XMAS  XMAS|||Driving home for Christmas|Christmas
Inside|FRANK|SEN/SE||Frankincense|Christmas
Over|FIR|HERE  HERE/HERE||Presents under the tree|Christmas
Stacked|+/OUTLET|||Advent (add vent)|Christmas
Plain|NOE|||Noel (no L)|Christmas
Stacked|Grrrr/+/2.54cms|||The Grinch (grr + inch)|Christmas
Stacked|JINGLE →/← JINGLE/JINGLE → END|||Jingle all the way|Christmas
Stacked|HORROR/DEC 24TH|||The Nightmare Before Christmas|Christmas
Stacked|EVE  EVE  EVE/HOLLY  HOLLY/→ CAROL|||A Christmas carol|Christmas
Stacked|CARIBBEAN/OFFSPRING/HEY  HI  HELLO|||Season's greetings (sea sons greetings)|Christmas
Stacked|CHRISTMAS/CHRISTMAS/CHRISTMAS/CHRISTMAS/→ CHRISTMAS|||Last Christmas|Christmas
'@

function New-Dingbat([string]$Layout, [string]$Text, [string]$Text2, [int]$N, [string]$Answer, [bool]$Mine = $false, [string]$Group = '') {
    if (-not $script:DingbatLayouts.Contains($Layout)) { $Layout = 'Plain' }
    if ($N -lt 2) { $N = 2 }; if ($N -gt 9) { $N = 9 }
    return [pscustomobject]@{ Layout = $Layout; Text = $Text; Text2 = $Text2; N = $N; Answer = $Answer; Mine = $Mine; Group = $Group }
}

function Get-DingbatBank {
    <# The ready-made dingbats, then the ones you kept (my-dingbats.json). #>
    $bank = New-Object Collections.Generic.List[object]
    foreach ($line in ($script:DingbatBankText -split "`r?`n")) {
        if (-not $line.Trim()) { continue }
        $f = $line.Split('|')
        $bank.Add((New-Dingbat $f[0] $f[1] $f[2] $(if ($f[3]) { [int]$f[3] } else { 2 }) $f[4] $false $(if ($f.Count -gt 5) { $f[5] } else { '' })))
    }
    foreach ($d in @(Read-MyDingbat)) { $bank.Add($d) }
    return , $bank
}

function Read-MyDingbat {
    if (-not (Test-Path -LiteralPath $script:MyBankPath)) { return @() }
    try {
        $j = Get-Content -LiteralPath $script:MyBankPath -Raw -Encoding UTF8 | ConvertFrom-Json
        return @(@($j) | Where-Object { $_ } | ForEach-Object { New-Dingbat "$($_.Layout)" "$($_.Text)" "$($_.Text2)" ([int]("0$($_.N)")) "$($_.Answer)" $true })
    } catch { Write-AppLog "my-dingbats.json couldn't be read: $($_.Exception.Message)"; return @() }
}

function Save-MyDingbat([object[]]$List) {
    $out = @($List | ForEach-Object { [pscustomobject]@{ Layout = $_.Layout; Text = $_.Text; Text2 = $_.Text2; N = $_.N; Answer = $_.Answer } })
    ConvertTo-Json -InputObject $out -Depth 4 | Set-Content -LiteralPath $script:MyBankPath -Encoding UTF8
}
#endregion LISTS

#region PAGES
# ---------------------------------------------------------------------------
#  The sheets, drawn in WPF: the page preview in the app and the printout are
#  the same thing. Paper is always white with black ink, whatever the look.
#  Sizes are in WPF units (1/96 inch): A4 is 793.7 x 1122.5.
# ---------------------------------------------------------------------------
$script:Inv = [Globalization.CultureInfo]::InvariantCulture
$script:UK  = [Globalization.CultureInfo]::GetCultureInfo('en-GB')
$script:PaperInk   = '#141414'
$script:PaperSoft  = '#5C5C5C'
$script:PaperLine  = '#BDBDBD'
$script:PaperTitle = $script:AccentColour
# Highlighter colours for the word search answers, one after another.
$script:Highlights = '#FFE066', '#9BE3B5', '#9CCCF5', '#F7A8C8', '#FFB877', '#C8B5F2', '#A6E8E0', '#E6E68A'

function Get-PageSize {
    if ($script:Settings.Paper -eq 'Letter') { return @(816.0, 1056.0) }
    return @(793.7, 1122.5)
}
$script:PageMargin = 58.0

function New-PaperBrush([string]$Colour) { return (New-Object Windows.Media.BrushConverter).ConvertFromString($Colour) }

function New-Text {
    param([string]$Text, [double]$Size = 14, [string]$Weight = 'Normal', [string]$Colour = $script:PaperInk, [string]$Margin = '0', [string]$Align = 'Left', [string]$Font = 'Segoe UI')
    $t = New-Object Windows.Controls.TextBlock
    $t.Text = $Text; $t.FontSize = $Size; $t.FontWeight = $Weight; $t.Foreground = New-PaperBrush $Colour
    $t.Margin = $Margin; $t.TextAlignment = $Align; $t.TextWrapping = 'Wrap'; $t.FontFamily = $Font
    return $t
}

function New-Paper {
    <# A blank page: a white sheet and the panel to put things on, inside the margins. Returns @(sheet, panel). #>
    $sz = Get-PageSize
    $sheet = New-Object Windows.Controls.Border
    $sheet.Width = $sz[0]; $sheet.Height = $sz[1]; $sheet.Background = [Windows.Media.Brushes]::White
    $panel = New-Object Windows.Controls.StackPanel
    $panel.Margin = New-Object Windows.Thickness $script:PageMargin
    $sheet.Child = $panel
    return @($sheet, $panel)
}

function Add-PageHeading([Windows.Controls.Panel]$Panel, [string]$Title, [string]$Under) {
    [void]$Panel.Children.Add((New-Text $Title 30 'Bold' $script:PaperTitle '0,0,0,4' 'Center'))
    if ($Under) { [void]$Panel.Children.Add((New-Text $Under 14 'Normal' $script:PaperSoft '0,0,0,18' 'Center')) }
}

function Get-WordSearchHow([int]$Level) {
    switch ($Level) {
        0 { 'The words go across and down.' }
        1 { 'The words go across, down and backwards.' }
        default { 'The words go every way: across, down, diagonally and backwards.' }
    }
}

function New-WordSearchPage($P, [bool]$Answers) {
    <# One page: the grid and the words to find. Answers rings every word and greys the other letters. #>
    $sz = Get-PageSize; $m = $script:PageMargin
    $paper = New-Paper; $panel = $paper[1]
    $words = @($P.Placed | ForEach-Object { $_.Display })
    $under = if ($Answers) { 'Answers' } else { "Find the $($words.Count) word$(if ($words.Count -ne 1) { 's' }) in the grid. $(Get-WordSearchHow ([int]$P.Level))" }
    Add-PageHeading $panel $P.Title $under
    $n = @($P.Rows).Count
    $longest = ($words | Measure-Object -Property Length -Maximum).Maximum
    $cols = if ($longest -le 11) { 4 } elseif ($longest -le 17) { 3 } else { 2 }
    $listH = [Math]::Ceiling($words.Count / $cols) * 25 + 30
    $avail = $sz[1] - 2 * $m - 95 - $listH
    $cs = [Math]::Min(44, [Math]::Min(($sz[0] - 2 * $m - 16) / $n, ($avail - 16) / $n))
    # The grid: highlighter rings underneath, letters on top, a border round it.
    $layer = New-Object Windows.Controls.Grid
    $layer.Width = $n * $cs; $layer.Height = $n * $cs
    $used = @{}
    if ($Answers) {
        $canvas = New-Object Windows.Controls.Canvas
        $i = 0
        foreach ($w in @($P.Placed)) {
            $len = $w.Word.Length
            $x1 = $w.Col * $cs + $cs / 2; $y1 = $w.Row * $cs + $cs / 2
            $x2 = ($w.Col + $w.DC * ($len - 1)) * $cs + $cs / 2; $y2 = ($w.Row + $w.DR * ($len - 1)) * $cs + $cs / 2
            $dist = [Math]::Sqrt(($x2 - $x1) * ($x2 - $x1) + ($y2 - $y1) * ($y2 - $y1))
            $th = $cs * 0.8
            $r = New-Object Windows.Shapes.Rectangle
            $r.Width = $dist + $th; $r.Height = $th; $r.RadiusX = $th / 2; $r.RadiusY = $th / 2
            $c = [Windows.Media.ColorConverter]::ConvertFromString($script:Highlights[$i % $script:Highlights.Count])
            $r.Fill = New-Object Windows.Media.SolidColorBrush ([Windows.Media.Color]::FromArgb(150, $c.R, $c.G, $c.B))
            $r.Stroke = New-Object Windows.Media.SolidColorBrush ([Windows.Media.Color]::FromArgb(200, [byte]($c.R * 0.55), [byte]($c.G * 0.55), [byte]($c.B * 0.55)))
            $r.StrokeThickness = 1.2
            $r.RenderTransformOrigin = New-Object Windows.Point 0.5, 0.5
            $r.RenderTransform = New-Object Windows.Media.RotateTransform ([Math]::Atan2($y2 - $y1, $x2 - $x1) * 180 / [Math]::PI)
            [Windows.Controls.Canvas]::SetLeft($r, ($x1 + $x2) / 2 - $r.Width / 2)
            [Windows.Controls.Canvas]::SetTop($r, ($y1 + $y2) / 2 - $th / 2)
            [void]$canvas.Children.Add($r)
            for ($k = 0; $k -lt $len; $k++) { $used["$($w.Row + $w.DR * $k),$($w.Col + $w.DC * $k)"] = $true }
            $i++
        }
        [void]$layer.Children.Add($canvas)
    }
    $letters = New-Object Windows.Controls.Primitives.UniformGrid
    $letters.Rows = $n; $letters.Columns = $n
    $fs = $cs * 0.56
    for ($r = 0; $r -lt $n; $r++) {
        $row = [string]$P.Rows[$r]
        for ($c = 0; $c -lt $n; $c++) {
            $on = $used.ContainsKey("$r,$c")
            $colour = if ($Answers -and -not $on) { '#A8A8A8' } else { $script:PaperInk }
            $t = New-Text ([string]$row[$c]) $fs $(if ($Answers -and $on) { 'Bold' } else { 'SemiBold' }) $colour '0' 'Center' 'Arial'
            $t.VerticalAlignment = 'Center'
            [void]$letters.Children.Add($t)
        }
    }
    [void]$layer.Children.Add($letters)
    $frame = New-Object Windows.Controls.Border
    $frame.BorderBrush = New-PaperBrush '#333333'; $frame.BorderThickness = 1.6; $frame.CornerRadius = 6; $frame.Padding = 7
    $frame.HorizontalAlignment = 'Center'; $frame.Child = $layer
    [void]$panel.Children.Add($frame)
    # The words to find.
    $list = New-Object Windows.Controls.Primitives.UniformGrid
    $list.Columns = $cols; $list.Margin = '10,22,10,0'
    foreach ($w in $words) { [void]$list.Children.Add((New-Text $w 15 'Normal' $script:PaperInk '0,0,0,6')) }
    [void]$panel.Children.Add($list)
    return $paper[0]
}

function New-WordSearchPages($P, [bool]$Answers) { return , @(New-WordSearchPage $P $Answers) }

# ----- Dingbats -------------------------------------------------------------

function Get-InsideParts([string]$Outer) {
    <# Where the inside word goes: at a / if there is one, else in the middle. #>
    $k = $Outer.IndexOf('/')
    if ($k -lt 0) { $k = $Outer.IndexOf('|') }
    if ($k -ge 0) { return @($Outer.Substring(0, $k), $Outer.Substring($k + 1)) }
    $h = [Math]::Floor($Outer.Length / 2)
    return @($Outer.Substring(0, $h), $Outer.Substring($h))
}

function New-DingbatVisual($D, [string]$Ink = $script:PaperInk) {
    <# The dingbat itself, drawn at its natural size (a Viewbox around it fits it to a tile). #>
    $font = 'Arial'; $big = 34
    $tb = { param($s, $size = $big, $weight = 'Bold') $t = New-Text $s $size $weight $Ink '0' 'Center' $font; $t.TextWrapping = 'NoWrap'; $t.HorizontalAlignment = 'Center'; $t }
    $text = [string]$D.Text; $text2 = [string]$D.Text2
    switch ($D.Layout) {
        'Stacked' {
            $sp = New-Object Windows.Controls.StackPanel
            foreach ($l in @($text -split '/') + @($(if ($text2) { $text2 -split '/' }))) { if ($l.Trim()) { [void]$sp.Children.Add((& $tb $l.Trim())) } }
            return $sp
        }
        'Over' {
            $sp = New-Object Windows.Controls.StackPanel
            $top = & $tb $text; [void]$sp.Children.Add($top)
            $bar = New-Object Windows.Controls.Border
            $bar.Height = 4; $bar.Background = New-PaperBrush $Ink; $bar.Margin = '0,4,0,6'; $bar.MinWidth = 60
            [void]$sp.Children.Add($bar)
            foreach ($l in @($text2 -split '/')) { if ($l.Trim()) { [void]$sp.Children.Add((& $tb $l.Trim())) } }
            return $sp
        }
        'Reversed' { $a = $text.ToCharArray(); [Array]::Reverse($a); return (& $tb (-join $a)) }
        'Repeated' {
            $g = New-Object Windows.Controls.Primitives.UniformGrid
            $g.Columns = if ($D.N -le 3) { $D.N } else { [Math]::Ceiling([Math]::Sqrt($D.N)) }
            for ($i = 0; $i -lt $D.N; $i++) { $t = & $tb $text 30; $t.Margin = '8,2'; [void]$g.Children.Add($t) }
            return $g
        }
        'BigSmall' {
            $sp = New-Object Windows.Controls.StackPanel; $sp.Orientation = 'Horizontal'
            if ($text) { $t = & $tb $text 64 'Black'; $t.VerticalAlignment = 'Bottom'; [void]$sp.Children.Add($t) }
            if ($text2) { $t = & $tb $text2 13 'Normal'; $t.VerticalAlignment = 'Bottom'; $t.Margin = '6,0,0,10'; [void]$sp.Children.Add($t) }
            if (-not $sp.Children.Count) { [void]$sp.Children.Add((& $tb ' ')) }
            return $sp
        }
        'Inside' {
            $parts = Get-InsideParts $text2
            return (& $tb ($parts[0] + $text + $parts[1]))
        }
        'UpsideDown' { $t = & $tb $text; $t.LayoutTransform = New-Object Windows.Media.RotateTransform 180; return $t }
        'Diagonal' { $t = & $tb $text; $t.LayoutTransform = New-Object Windows.Media.RotateTransform -32; return $t }
        { $_ -in 'GoingUp', 'GoingDown' } {
            $sp = New-Object Windows.Controls.StackPanel
            $chars = @($text.ToCharArray() | Where-Object { $_ -ne ' ' })
            if ($D.Layout -eq 'GoingUp') { [Array]::Reverse($chars) }
            foreach ($ch in $chars) { $t = & $tb ([string]$ch) 28; $t.Margin = '0,-3,0,-3'; [void]$sp.Children.Add($t) }
            return $sp
        }
        'Spaced' { return (& $tb (($text.ToCharArray() | ForEach-Object { if ($_ -eq ' ') { '   ' } else { [string]$_ } }) -join '   ')) }
        'Crossed' {
            $g = New-Object Windows.Controls.Grid
            [void]$g.Children.Add((& $tb $text))
            $line = New-Object Windows.Controls.Border
            $line.Height = 4; $line.Background = New-PaperBrush $Ink; $line.VerticalAlignment = 'Center'; $line.Margin = '-6,2,-6,0'
            [void]$g.Children.Add($line)
            return $g
        }
        'Mirror' { $t = & $tb $text; $t.LayoutTransform = New-Object Windows.Media.ScaleTransform -1, 1; return $t }
        'Box' {
            $sp = New-Object Windows.Controls.StackPanel; $sp.Orientation = 'Horizontal'
            $b = New-Object Windows.Controls.Border
            $b.BorderBrush = New-PaperBrush $Ink; $b.BorderThickness = 4; $b.Padding = '14,8'; $b.MinWidth = 70; $b.MinHeight = 64; $b.VerticalAlignment = 'Center'
            $b.Child = (& $tb $text)
            [void]$sp.Children.Add($b)
            if ($text2) { $t = & $tb $text2; $t.Margin = '16,0,0,0'; $t.VerticalAlignment = 'Center'; [void]$sp.Children.Add($t) }
            return $sp
        }
        default { return (& $tb $text) }
    }
}

function New-DingbatFit($D, [double]$W, [double]$H, [string]$Ink = $script:PaperInk) {
    <# The dingbat fitted into W x H (shrunk if too big, never stretched past its own size). #>
    $vb = New-Object Windows.Controls.Viewbox
    $vb.Stretch = 'Uniform'; $vb.StretchDirection = 'DownOnly'; $vb.Width = $W; $vb.Height = $H
    $vb.Child = New-DingbatVisual $D $Ink
    return $vb
}

function New-DingbatPages($P, [bool]$Answers) {
    <# 12 to a page (3 across, 4 down), each with its number and a line for the answer (or the answer). #>
    $items = @($P.Items)
    $pages = New-Object Collections.Generic.List[object]
    $sz = Get-PageSize; $m = $script:PageMargin
    $perPage = 12
    $count = [Math]::Max(1, [Math]::Ceiling($items.Count / $perPage))
    for ($pg = 0; $pg -lt $count; $pg++) {
        $paper = New-Paper; $panel = $paper[1]
        $under = if ($Answers) { 'Answers' } else { 'What does each one mean?' }
        if ($count -gt 1) { $under += "   ·   page $($pg + 1) of $count" }
        Add-PageHeading $panel $P.Title $under
        $grid = New-Object Windows.Controls.Primitives.UniformGrid
        $grid.Columns = 3
        $tileW = ($sz[0] - 2 * $m) / 3; $tileH = ($sz[1] - 2 * $m - 100) / 4
        for ($k = $pg * $perPage; $k -lt [Math]::Min($items.Count, ($pg + 1) * $perPage); $k++) {
            $d = $items[$k]
            $tile = New-Object Windows.Controls.Border
            $tile.Width = $tileW - 12; $tile.Height = $tileH - 12; $tile.Margin = 6
            $tile.BorderBrush = New-PaperBrush $script:PaperLine; $tile.BorderThickness = 1.2; $tile.CornerRadius = 8
            $dock = New-Object Windows.Controls.DockPanel; $dock.Margin = '10,8,10,8'
            $num = New-Text "$($k + 1)" 15 'Bold' $script:PaperTitle
            [Windows.Controls.DockPanel]::SetDock($num, 'Top'); [void]$dock.Children.Add($num)
            $foot = if ($Answers) { New-Text $d.Answer 14 'SemiBold' $script:PaperInk '0,6,0,0' 'Center' }
                    else { $l = New-Object Windows.Controls.Border; $l.Height = 1.2; $l.Background = New-PaperBrush $script:PaperSoft; $l.Margin = '6,22,6,4'; $l }
            [Windows.Controls.DockPanel]::SetDock($foot, 'Bottom'); [void]$dock.Children.Add($foot)
            [void]$dock.Children.Add((New-DingbatFit $d ($tileW - 44) ($tileH - 100)))
            $tile.Child = $dock
            [void]$grid.Children.Add($tile)
        }
        if (-not $items.Count) { [void]$panel.Children.Add((New-Text 'No dingbats yet: add some from the bank, or make your own.' 15 'Normal' $script:PaperSoft '0,30,0,0' 'Center')) }
        [void]$panel.Children.Add($grid)
        $pages.Add($paper[0])
    }
    return , $pages.ToArray()
}

# ----- Anagrams -------------------------------------------------------------

function Get-LetterCount([string]$Answer) {
    $parts = @(($Answer -replace '[^\p{L}\p{N}\s]', '').Trim() -split '\s+' | Where-Object { $_ } | ForEach-Object { $_.Length })
    return "($($parts -join ', '))"
}

function Format-Spread([string]$S) {
    <# S C R A M B L E D  with a wider gap between words. #>
    return (($S.Trim() -split ' ') | ForEach-Object { ($_.ToCharArray() | ForEach-Object { [string]$_ }) -join ' ' }) -join '     '
}

function New-AnagramPages($P, [bool]$Answers) {
    $items = @($P.Items)
    $pages = New-Object Collections.Generic.List[object]
    $per = if ($Answers) { 22 } else { 14 }
    $count = [Math]::Max(1, [Math]::Ceiling($items.Count / $per))
    for ($pg = 0; $pg -lt $count; $pg++) {
        $paper = New-Paper; $panel = $paper[1]
        $under = if ($Answers) { 'Answers' } else { 'Unscramble the letters.' }
        if ($count -gt 1) { $under += "   ·   page $($pg + 1) of $count" }
        Add-PageHeading $panel $P.Title $under
        for ($k = $pg * $per; $k -lt [Math]::Min($items.Count, ($pg + 1) * $per); $k++) {
            $it = $items[$k]
            $row = New-Object Windows.Controls.Grid
            $row.Margin = if ($Answers) { '0,0,0,10' } else { '0,0,0,16' }
            foreach ($w in 44, 0, $(if ($Answers) { 260 } else { 230 })) {
                $cd = New-Object Windows.Controls.ColumnDefinition
                $cd.Width = if ($w) { New-Object Windows.GridLength $w } else { New-Object Windows.GridLength 1, 'Star' }
                [void]$row.ColumnDefinitions.Add($cd)
            }
            $num = New-Text "$($k + 1)." 16 'Bold' $script:PaperTitle
            [void]$row.Children.Add($num)
            $mid = New-Object Windows.Controls.StackPanel
            $scr = Format-Spread $it.Scrambled
            if ($P.ShowCount) { $scr += "   $(Get-LetterCount $it.Answer)" }
            [void]$mid.Children.Add((New-Text $scr $(if ($Answers) { 15 } else { 19 }) 'Bold' $script:PaperInk '0' 'Left' 'Consolas'))
            if ($P.ShowHints -and $it.Hint -and -not $Answers) { [void]$mid.Children.Add((New-Text $it.Hint 13 'Normal' $script:PaperSoft '0,2,0,0')) }
            [Windows.Controls.Grid]::SetColumn($mid, 1); [void]$row.Children.Add($mid)
            if ($Answers) {
                $a = New-Text $it.Answer 15 'SemiBold' $script:PaperInk
                [Windows.Controls.Grid]::SetColumn($a, 2); [void]$row.Children.Add($a)
            } else {
                $l = New-Object Windows.Controls.Border
                $l.Height = 1.2; $l.Background = New-PaperBrush $script:PaperSoft; $l.VerticalAlignment = 'Bottom'; $l.Margin = '0,0,0,4'
                [Windows.Controls.Grid]::SetColumn($l, 2); [void]$row.Children.Add($l)
            }
            [void]$panel.Children.Add($row)
        }
        if (-not $items.Count) { [void]$panel.Children.Add((New-Text 'Type some answers and press Scramble.' 15 'Normal' $script:PaperSoft '0,30,0,0' 'Center')) }
        $pages.Add($paper[0])
    }
    return , $pages.ToArray()
}

function Get-PuzzlePages($P, [bool]$Answers) {
    switch ($P.Type) {
        'WordSearch' { return (New-WordSearchPages $P $Answers) }
        'Dingbats'   { return (New-DingbatPages $P $Answers) }
        default      { return (New-AnagramPages $P $Answers) }
    }
}
#endregion PAGES

#region WORD-AND-PRINT
# ---------------------------------------------------------------------------
#  Word files (two: the puzzle and its answers) and printing
# ---------------------------------------------------------------------------
function ConvertTo-PngByte([Windows.FrameworkElement]$Element, [double]$W, [double]$H) {
    <# Draws a WPF element on white at twice the size (sharp in print) and returns the PNG. #>
    $holder = New-Object Windows.Controls.Border
    $holder.Background = [Windows.Media.Brushes]::White; $holder.Width = $W; $holder.Height = $H; $holder.Child = $Element
    $holder.Measure((New-Object Windows.Size $W, $H)); $holder.Arrange((New-Object Windows.Rect 0, 0, $W, $H)); $holder.UpdateLayout()
    $rtb = New-Object Windows.Media.Imaging.RenderTargetBitmap ([int]($W * 2)), ([int]($H * 2)), 192, 192, ([Windows.Media.PixelFormats]::Pbgra32)
    $rtb.Render($holder)
    $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder
    $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($rtb))
    $ms = New-Object IO.MemoryStream
    $enc.Save($ms)
    return , $ms.ToArray()
}

function New-Docx([string]$Title) {
    $doc = New-Object PuzzleMakerCore.Docx
    $doc.Accent = $script:AccentColour.TrimStart('#')
    $doc.Letter = ($script:Settings.Paper -eq 'Letter')
    $doc.Footer = $Title
    return $doc
}

function Write-WordSearchDocx($P, [bool]$Answers, [string]$Path) {
    $doc = New-Docx $P.Title
    $words = @($P.Placed | ForEach-Object { $_.Display })
    $doc.Add($doc.Para($doc.Run($P.Title), 'Title'))
    $doc.Add($doc.Para($doc.Run($(if ($Answers) { 'Answers' } else { "Find the $($words.Count) word$(if ($words.Count -ne 1) { 's' }) in the grid. $(Get-WordSearchHow ([int]$P.Level))" })), 'Subtitle'))
    $n = @($P.Rows).Count
    $longest = ($words | Measure-Object -Property Length -Maximum).Maximum
    $cols = if ($longest -le 11) { 4 } elseif ($longest -le 17) { 3 } else { 2 }
    $listTw = ([Math]::Ceiling($words.Count / $cols)) * 330 + 400
    $availTw = $doc.PageHeight - 2 * [PuzzleMakerCore.Docx]::Margin - 2300 - $listTw
    $cell = [int][Math]::Min(700, [Math]::Min($doc.TextWidth / $n, $availTw / $n))
    $mark = New-Object 'bool[]' ($n * $n)
    if ($Answers) { foreach ($w in @($P.Placed)) { for ($k = 0; $k -lt $w.Word.Length; $k++) { $mark[($w.Row + $w.DR * $k) * $n + $w.Col + $w.DC * $k] = $true } } }
    $doc.Add($doc.Grid([string[]]@($P.Rows), $(if ($Answers) { $mark } else { $null }), $cell, ($cell / 20.0 * 0.58), 'FFE680', $Answers))
    $doc.Add($doc.Para('', $null, $null, $false, 0, 160))
    $rows = New-Object 'Collections.Generic.List[string[]]'
    for ($i = 0; $i -lt $words.Count; $i += $cols) {
        $r = New-Object 'string[]' $cols
        for ($c = 0; $c -lt $cols -and $i + $c -lt $words.Count; $c++) { $r[$c] = $doc.Para($doc.Run($words[$i + $c], $false, $false, 12), $null, $null, $false, 0, 0) }
        $rows.Add($r)
    }
    if ($rows.Count) {
        $wd = [int]($doc.TextWidth / $cols)
        $doc.Add($doc.Table($rows, [int[]](@(1..$cols) | ForEach-Object { $wd }), $false, 0, 'top'))
    }
    $doc.Save($Path)
}

function Write-DingbatDocx($P, [bool]$Answers, [string]$Path) {
    $doc = New-Docx $P.Title
    $doc.Add($doc.Para($doc.Run($P.Title), 'Title'))
    $doc.Add($doc.Para($doc.Run($(if ($Answers) { 'Answers' } else { 'What does each one mean?' })), 'Subtitle'))
    $items = @($P.Items)
    $colW = [int]($doc.TextWidth / 3)
    $rows = New-Object 'Collections.Generic.List[string[]]'
    for ($i = 0; $i -lt $items.Count; $i += 3) {
        $r = New-Object 'string[]' 3
        for ($c = 0; $c -lt 3 -and $i + $c -lt $items.Count; $c++) {
            $d = $items[$i + $c]
            $png = ConvertTo-PngByte (New-DingbatFit $d 280 150) 300 165
            $x = $doc.Para($doc.Run("$($i + $c + 1)", $true, $false, 12, $doc.Accent), $null, $null, $false, 0, 0) +
                 $doc.Para($doc.Picture($png, 600, 330, $colW - 260, 1650), $null, 'center', $false, 0, 60)
            if ($Answers) { $x += $doc.Para($doc.Run($d.Answer, $true, $false, 11), $null, 'center', $false, 0, 40) }
            else { $x += $doc.Para($doc.Tab(), $null, $null, $false, 120, 40, $doc.LineTab($colW - 300)) }
            $r[$c] = $x
        }
        $rows.Add($r)
    }
    if ($rows.Count) { $doc.Add($doc.Table($rows, [int[]]@($colW, $colW, $colW), $true, 2600, 'top', 'D0D0D0')) }
    $doc.Save($Path)
}

function Write-AnagramDocx($P, [bool]$Answers, [string]$Path) {
    $doc = New-Docx $P.Title
    $doc.Add($doc.Para($doc.Run($P.Title), 'Title'))
    $doc.Add($doc.Para($doc.Run($(if ($Answers) { 'Answers' } else { 'Unscramble the letters.' })), 'Subtitle'))
    $items = @($P.Items)
    $tw = $doc.TextWidth
    $widths = [int[]]@(620, ($tw - 620 - 3600), 3600)
    $rows = New-Object 'Collections.Generic.List[string[]]'
    for ($k = 0; $k -lt $items.Count; $k++) {
        $it = $items[$k]
        $scr = Format-Spread $it.Scrambled
        if ($P.ShowCount) { $scr += "   $(Get-LetterCount $it.Answer)" }
        $mid = $doc.Para($doc.Run($scr, $true, $false, $(if ($Answers) { 12 } else { 15 }), $null, 0, 'Consolas'), $null, $null, $false, 0, 0)
        if ($P.ShowHints -and $it.Hint -and -not $Answers) { $mid += $doc.Para($doc.Run($it.Hint, $false, $true, 10.5, $doc.Soft), $null, $null, $false, 0, 0) }
        $last = if ($Answers) { $doc.Para($doc.Run($it.Answer, $true, $false, 12), $null, $null, $false, 0, 0) }
                else { $doc.Para($doc.Tab(), $null, $null, $false, 0, 0, $doc.LineTab(3380)) }
        $rows.Add([string[]]@($doc.Para($doc.Run("$($k + 1).", $true, $false, 12, $doc.Accent), $null, $null, $false, 0, 0), $mid, $last))
    }
    if ($rows.Count) { $doc.Add($doc.Table($rows, $widths, $false, $(if ($Answers) { 0 } else { 700 }), 'bottom')) }
    $doc.Save($Path)
}

function Get-SafeName([string]$Name) {
    $s = ($Name -replace '[\\/:*?"<>|]', ' ' -replace '\s+', ' ').Trim().TrimEnd('.')
    if (-not $s) { $s = 'Puzzle' }
    if ($s.Length -gt 80) { $s = $s.Substring(0, 80).Trim() }
    return $s
}

function Save-PuzzleWord($P) {
    <# Two Word files, "<title>.docx" and "<title> - Answers.docx", in <output folder>\<title>\. Returns the folder, or $null. #>
    $root = Get-OutputFolder
    if (-not $root) { return $null }
    $name = Get-SafeName $P.Title
    $dir = Join-Path $root $name
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $one = Join-Path $dir "$name.docx"; $two = Join-Path $dir "$name - Answers.docx"
    try {
        switch ($P.Type) {
            'WordSearch' { Write-WordSearchDocx $P $false $one; Write-WordSearchDocx $P $true $two }
            'Dingbats'   { Write-DingbatDocx $P $false $one; Write-DingbatDocx $P $true $two }
            default      { Write-AnagramDocx $P $false $one; Write-AnagramDocx $P $true $two }
        }
    } catch [IO.IOException] {
        [void](Show-AppMessage "Couldn't write the Word files in`n$dir`n`nIf one is open in Word, close it and try again.`n`n($($_.Exception.Message))")
        return $null
    }
    Write-AppLog "Saved Word sheets for '$($P.Title)' in $dir"
    return $dir
}

function Get-OutputFolder {
    <# The folder for Word sheets. The first time, the user picks it (nothing is chosen for them). #>
    $f = [string]$script:Settings.OutputFolder
    if ($f -and (Test-Path -LiteralPath $f)) { return $f }
    $msg = if ($f) { "The folder for Word sheets isn't there any more:`n$f`n`nChoose another?" } else { 'Choose the folder where your Word sheets go. Each puzzle gets a folder of its own inside it. (You can change it in Settings.)' }
    if (-not (Show-AppMessage $msg -YesText 'Choose a folder...' -NoText 'Cancel')) { return $null }
    $pick = Select-Folder 'Where should Word sheets go?' $f
    if (-not $pick) { return $null }
    $script:Settings.OutputFolder = $pick; Save-AppSetting
    return $pick
}

function Select-Folder([string]$Title, [string]$Start) {
    $dlg = New-Object HomeTools.FolderDialog
    $dlg.Description = $Title
    if ($Start) { $dlg.SelectedPath = $Start } else { $dlg.SelectedPath = [Environment]::GetFolderPath('MyDocuments') }
    try { if ($dlg.ShowDialog($script:Window) -eq 'OK') { return $dlg.SelectedPath } } finally { $dlg.Dispose() }
    return $null
}

function Invoke-PrintPuzzle($P, [string]$Which) {
    <# Which: Both, Puzzle or Answers. The same pages as the preview, on the printer you pick. #>
    $pd = New-Object Windows.Controls.PrintDialog
    $pd.UserPageRangeEnabled = $true
    if (-not $pd.ShowDialog()) { return }
    $sz = Get-PageSize
    $doc = New-Object Windows.Documents.FixedDocument
    $doc.DocumentPaginator.PageSize = New-Object Windows.Size $sz[0], $sz[1]
    $list = @()
    if ($Which -ne 'Answers') { $list += @(Get-PuzzlePages $P $false) }
    if ($Which -ne 'Puzzle') { $list += @(Get-PuzzlePages $P $true) }
    foreach ($el in $list) {
        $fp = New-Object Windows.Documents.FixedPage
        $fp.Width = $sz[0]; $fp.Height = $sz[1]
        [void]$fp.Children.Add($el)
        $pc = New-Object Windows.Documents.PageContent
        ([Windows.Markup.IAddChild]$pc).AddChild($fp)
        [void]$doc.Pages.Add($pc)
    }
    $pd.PrintDocument($doc.DocumentPaginator, "$script:AppName - $($P.Title)")
    Write-AppLog "Printed '$($P.Title)' ($Which, $($list.Count) page(s))"
}
#endregion WORD-AND-PRINT

#region STORE
# ---------------------------------------------------------------------------
#  My puzzles: one JSON file each in %APPDATA%\Puzzle Maker\puzzles
# ---------------------------------------------------------------------------
function New-PuzzleId { return ((Get-Date).ToString('yyyyMMdd-HHmmss', $script:Inv) + '-' + ([guid]::NewGuid().ToString('N').Substring(0, 6))) }

function Save-Puzzle($P) {
    if (-not $P.Id) { $P.Id = New-PuzzleId }
    $P.Updated = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', $script:Inv)
    $path = Join-Path $script:PuzzleDir "$($P.Id).json"
    ConvertTo-Json -InputObject ([pscustomobject]$P) -Depth 6 | Set-Content -LiteralPath $path -Encoding UTF8
    Write-AppLog "Saved puzzle '$($P.Title)' ($($P.Type))"
}

function Get-SavedPuzzle {
    $list = foreach ($f in @(Get-ChildItem -LiteralPath $script:PuzzleDir -Filter '*.json' -File -ErrorAction SilentlyContinue)) {
        try {
            $j = Get-Content -LiteralPath $f.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
            if (-not $j.Type) { continue }
            $kind = switch ($j.Type) { 'WordSearch' { 'Word search' } 'Dingbats' { 'Dingbats' } default { 'Anagrams' } }
            $size = switch ($j.Type) {
                'WordSearch' { "$(@($j.Placed).Count) words, $(@($j.Rows).Count) x $(@($j.Rows).Count)" }
                'Dingbats'   { "$(@($j.Items).Count) dingbats" }
                default      { "$(@($j.Items).Count) anagrams" }
            }
            $when = [datetime]::MinValue
            [void][datetime]::TryParseExact("$($j.Updated)", 'yyyy-MM-dd HH:mm:ss', $script:Inv, 'None', [ref]$when)
            [pscustomobject]@{ Path = $f.FullName; Title = [string]$j.Title; Kind = $kind; When = $when
                Line = "$kind  ·  $size  ·  saved $($when.ToString('d MMM yyyy, HH:mm', $script:UK))"; Data = $j }
        } catch { Write-AppLog "Couldn't read $($f.Name): $($_.Exception.Message)" }
    }
    return ($list | Sort-Object When -Descending)
}
#endregion STORE

#region WINDOW
# ---------------------------------------------------------------------------
#  The main window: Word search, Dingbats, Anagrams and My puzzles tabs.
#  Each puzzle tab has its settings on the left and the page (as it prints) on the right.
# ---------------------------------------------------------------------------
function Get-PreviewXaml([string]$P) {
    <# The right-hand side of a puzzle tab: Puzzle/Answers, New, Save, Save to Word, Print, and the page. #>
    return @"
        <DockPanel>
          <DockPanel DockPanel.Dock="Top" Margin="0,0,0,12">
            <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
              <RadioButton x:Name="${P}ShowPuzzle" GroupName="${P}Show" Style="{StaticResource Switch}" Tag="6,0,0,6" Content="Puzzle" IsChecked="True"/>
              <RadioButton x:Name="${P}ShowAnswers" GroupName="${P}Show" Style="{StaticResource Switch}" Tag="0,6,6,0" Content="Answers" Margin="-1,0,0,0"/>
            </StackPanel>
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
              <Button x:Name="${P}New" Content="New" ToolTip="Start a new puzzle of this kind"/>
              <Button x:Name="${P}Save" Content="Save" ToolTip="Keep it in My puzzles (Ctrl+S)"/>
              <Button x:Name="${P}Word" Content="Save to Word" ToolTip="The puzzle and its answers as two Word files, in a folder of their own"/>
              <Button x:Name="${P}Print" Style="{StaticResource Accent}" Content="Print..." Margin="0" ToolTip="Print the puzzle, the answers or both (Ctrl+P)"/>
            </StackPanel>
          </DockPanel>
          <Border Background="{Band}" BorderBrush="{Line}" BorderThickness="1" CornerRadius="8">
            <ScrollViewer x:Name="${P}Scroll" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Padding="0,14">
              <StackPanel x:Name="${P}Pages" HorizontalAlignment="Center"/>
            </ScrollViewer>
          </Border>
        </DockPanel>
"@
}

$mainXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="1540" Height="1030" MinWidth="1180" MinHeight="780" WindowStartupLocation="CenterScreen"
        FontFamily="Segoe UI" FontSize="14" Background="{Page}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <DockPanel Background="{Page}">
    <Border DockPanel.Dock="Top" Background="{Card}" Padding="22,14,22,10">
      <DockPanel>
        <Image x:Name="Logo" Width="42" Height="42" Margin="0,0,14,0" RenderOptions.BitmapScalingMode="HighQuality"/>
        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
          <Button x:Name="BtnSettings" Content="Settings" MinWidth="84"/>
          <Button x:Name="BtnHelp" Content="Help" MinWidth="70"/>
          <Button x:Name="BtnAbout" Content="About" MinWidth="70" Margin="0"/>
        </StackPanel>
        <StackPanel VerticalAlignment="Center">
          <TextBlock Text="Puzzle Maker" FontSize="20" FontWeight="SemiBold"/>
          <TextBlock Text="Word searches, dingbats and anagrams to print, with answer sheets" Foreground="{Soft}"/>
        </StackPanel>
      </DockPanel>
    </Border>
    <Border DockPanel.Dock="Bottom" Background="{Card}" BorderBrush="{Line}" BorderThickness="0,1,0,0" Padding="22,8">
      <TextBlock x:Name="TxtStatus" Foreground="{Soft}" TextTrimming="CharacterEllipsis"/>
    </Border>
    <TabControl x:Name="Tabs">

      <TabItem Header="Word search">
        <Grid Margin="22,18,22,16">
          <Grid.ColumnDefinitions><ColumnDefinition Width="450"/><ColumnDefinition Width="22"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
          <DockPanel>
            <StackPanel DockPanel.Dock="Top">
              <TextBlock Style="{StaticResource Label}" Margin="0,0,0,4" Text="Title"/>
              <TextBox x:Name="WsTitle" Style="{StaticResource ClearBox}"/>
              <TextBlock Style="{StaticResource Label}" Text="Ready-made list"/>
              <DockPanel>
                <Button x:Name="WsLoad" DockPanel.Dock="Right" Content="Load" Margin="8,4,0,0"/>
                <ComboBox x:Name="WsTheme"/>
              </DockPanel>
              <TextBlock Style="{StaticResource Label}" Text="Words to hide (one a line)"/>
            </StackPanel>
            <StackPanel DockPanel.Dock="Bottom">
              <Grid Margin="0,4,0,0">
                <Grid.ColumnDefinitions><ColumnDefinition Width="130"/><ColumnDefinition Width="14"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
                <StackPanel><TextBlock Style="{StaticResource Label}" Text="Grid size"/><ComboBox x:Name="WsSize"/></StackPanel>
                <StackPanel Grid.Column="2"><TextBlock Style="{StaticResource Label}" Text="How hard"/><ComboBox x:Name="WsLevel">
                  <ComboBoxItem Content="Easy: across and down"/>
                  <ComboBoxItem Content="Medium: and backwards"/>
                  <ComboBoxItem Content="Hard: every way, diagonals too"/>
                </ComboBox></StackPanel>
              </Grid>
              <StackPanel Orientation="Horizontal" Margin="0,16,0,0">
                <Button x:Name="WsMake" Style="{StaticResource Accent}" Content="Make it" MinWidth="110"/>
                <Button x:Name="WsShuffle" Content="Shuffle again" IsEnabled="False"/>
              </StackPanel>
              <TextBlock x:Name="WsReport" TextWrapping="Wrap" Margin="0,12,0,0" Foreground="{Soft}"/>
            </StackPanel>
            <TextBox x:Name="WsWords" Style="{StaticResource ClearArea}" MinHeight="120" FontFamily="Consolas" FontSize="14"/>
          </DockPanel>
          <ContentControl Grid.Column="2" x:Name="WsRight"/>
        </Grid>
      </TabItem>

      <TabItem Header="Dingbats">
        <Grid Margin="22,18,22,16">
          <Grid.ColumnDefinitions><ColumnDefinition Width="410"/><ColumnDefinition Width="18"/><ColumnDefinition Width="345"/><ColumnDefinition Width="22"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
          <DockPanel>
            <StackPanel DockPanel.Dock="Top">
              <TextBlock Style="{StaticResource Label}" Margin="0,0,0,4" Text="Title"/>
              <TextBox x:Name="DbTitle" Style="{StaticResource ClearBox}"/>
              <TextBlock Style="{StaticResource Label}" x:Name="DbBankLabel" Text="The bank"/>
              <TextBox x:Name="DbSearch" Style="{StaticResource ClearBox}" ToolTip="Find by answer or by the words in it. Type Christmas for the Christmas ones."/>
            </StackPanel>
            <WrapPanel DockPanel.Dock="Bottom" Margin="0,10,0,0">
              <Button x:Name="DbAdd" Style="{StaticResource Accent}" Content="Add to puzzle" ToolTip="Adds the ones picked in the bank (Ctrl+click picks more than one)"/>
              <Button x:Name="DbRandom" Content="Random 12" ToolTip="Swaps the puzzle's dingbats for 12 picked at random from the bank"/>
              <Button x:Name="DbForget" Content="Remove from my bank" Margin="0,8,0,0" IsEnabled="False" ToolTip="Takes away a dingbat you kept (the ready-made ones stay)"/>
            </WrapPanel>
            <ListBox x:Name="DbBank" Style="{StaticResource MiniList}" Margin="0,8,0,0" SelectionMode="Extended" VirtualizingPanel.IsVirtualizing="True"/>
          </DockPanel>
          <Grid Grid.Column="2">
            <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*" MinHeight="110"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
            <TextBlock Style="{StaticResource Label}" Margin="0,0,0,4" x:Name="DbCount" Text="In this puzzle"/>
            <ListBox Grid.Row="1" x:Name="DbItems" Style="{StaticResource MiniList}"/>
            <StackPanel Grid.Row="2" Orientation="Horizontal" Margin="0,8,0,0">
              <Button x:Name="DbUp" Style="{StaticResource Icon}" Content="&#xE70E;" ToolTip="Move up"/>
              <Button x:Name="DbDown" Style="{StaticResource Icon}" Content="&#xE70D;" ToolTip="Move down"/>
              <Button x:Name="DbRemove" Style="{StaticResource Small}" Content="Remove"/>
              <Button x:Name="DbClearAll" Style="{StaticResource Small}" Content="Clear all" Margin="0"/>
            </StackPanel>
            <Border Grid.Row="3" Style="{StaticResource Card}" Padding="14,4,14,12" Margin="0,14,0,0">
              <StackPanel>
                <TextBlock Style="{StaticResource Section}" Margin="0,8,0,0" Text="Make your own"/>
                <ComboBox x:Name="DbLayout"/>
                <TextBlock x:Name="DbLayoutHelp" TextWrapping="Wrap" Foreground="{Soft}" FontSize="12.5" Margin="0,6,0,0"/>
                <Grid Margin="0,2,0,0">
                  <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="8"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
                  <StackPanel><TextBlock Style="{StaticResource Label}" Margin="0,8,0,4" Text="Words"/><TextBox x:Name="DbText" Style="{StaticResource ClearBox}"/></StackPanel>
                  <StackPanel Grid.Column="2" x:Name="DbText2Box"><TextBlock Style="{StaticResource Label}" Margin="0,8,0,4" Text="Second words"/><TextBox x:Name="DbText2" Style="{StaticResource ClearBox}"/></StackPanel>
                </Grid>
                <StackPanel x:Name="DbTimesBox" Orientation="Horizontal" Margin="0,8,0,0">
                  <TextBlock Text="Times" Foreground="{Soft}" VerticalAlignment="Center" Margin="0,0,10,0"/>
                  <ComboBox x:Name="DbTimes" Width="80" Margin="0"/>
                </StackPanel>
                <TextBlock Style="{StaticResource Label}" Margin="0,8,0,4" Text="Answer"/>
                <TextBox x:Name="DbAnswer" Style="{StaticResource ClearBox}"/>
                <Border Background="White" CornerRadius="6" Height="104" Margin="0,10,0,0" BorderBrush="{Line}" BorderThickness="1">
                  <ContentControl x:Name="DbOwnPreview" HorizontalAlignment="Center" VerticalAlignment="Center"/>
                </Border>
                <StackPanel Orientation="Horizontal" Margin="0,10,0,0">
                  <Button x:Name="DbOwnAdd" Style="{StaticResource Accent}" Content="Add to puzzle"/>
                  <Button x:Name="DbOwnKeep" Content="Keep in my bank" Margin="0"/>
                </StackPanel>
              </StackPanel>
            </Border>
          </Grid>
          <ContentControl Grid.Column="4" x:Name="DbRight"/>
        </Grid>
      </TabItem>

      <TabItem Header="Anagrams">
        <Grid Margin="22,18,22,16">
          <Grid.ColumnDefinitions><ColumnDefinition Width="450"/><ColumnDefinition Width="22"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
          <DockPanel>
            <StackPanel DockPanel.Dock="Top">
              <TextBlock Style="{StaticResource Label}" Margin="0,0,0,4" Text="Title"/>
              <TextBox x:Name="AnTitle" Style="{StaticResource ClearBox}"/>
              <TextBlock Style="{StaticResource Label}" Text="Ready-made list"/>
              <DockPanel>
                <Button x:Name="AnLoad" DockPanel.Dock="Right" Content="Load" Margin="8,4,0,0"/>
                <ComboBox x:Name="AnTheme"/>
              </DockPanel>
              <TextBlock Style="{StaticResource Label}" TextWrapping="Wrap" Text="Answers, one a line. A hint goes after a colon:  Paris: capital of France"/>
            </StackPanel>
            <StackPanel DockPanel.Dock="Bottom">
              <CheckBox x:Name="AnKeepSpaces" Content="Keep the spaces between words" IsChecked="True"/>
              <CheckBox x:Name="AnShowCount" Content="Show how many letters, like (3, 5)"/>
              <CheckBox x:Name="AnShowHints" Content="Show the hints" IsChecked="True"/>
              <StackPanel Orientation="Horizontal" Margin="0,16,0,0">
                <Button x:Name="AnMake" Style="{StaticResource Accent}" Content="Scramble" MinWidth="110"/>
                <Button x:Name="AnShuffle" Content="Scramble again" IsEnabled="False"/>
              </StackPanel>
              <TextBlock x:Name="AnReport" TextWrapping="Wrap" Margin="0,12,0,0" Foreground="{Soft}"/>
            </StackPanel>
            <TextBox x:Name="AnList" Style="{StaticResource ClearArea}" MinHeight="120"/>
          </DockPanel>
          <ContentControl Grid.Column="2" x:Name="AnRight"/>
        </Grid>
      </TabItem>

      <TabItem Header="My puzzles">
        <DockPanel Margin="22,18,22,16">
          <DockPanel DockPanel.Dock="Top" Margin="0,0,0,12">
            <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
              <Button x:Name="MpOpen" Style="{StaticResource Accent}" Content="Open" MinWidth="90" IsEnabled="False"/>
              <Button x:Name="MpDelete" Content="Delete" IsEnabled="False"/>
              <Button x:Name="MpFolder" Content="Open the sheets folder" Margin="0"/>
            </StackPanel>
            <TextBox x:Name="MpSearch" Style="{StaticResource ClearBox}" Width="380" HorizontalAlignment="Left" ToolTip="Find by title or kind"/>
          </DockPanel>
          <TextBlock x:Name="MpEmpty" DockPanel.Dock="Top" Foreground="{Soft}" Margin="2,0,0,10" TextWrapping="Wrap"/>
          <ListBox x:Name="MpList" Style="{StaticResource MiniList}">
            <ListBox.ItemTemplate><DataTemplate>
              <StackPanel Margin="2,2">
                <TextBlock Text="{Binding Title}" FontSize="15" FontWeight="SemiBold"/>
                <TextBlock Text="{Binding Line}" Foreground="{Soft}" Margin="0,2,0,0"/>
              </StackPanel>
            </DataTemplate></ListBox.ItemTemplate>
          </ListBox>
        </DockPanel>
      </TabItem>
    </TabControl>
  </DockPanel>
</Window>
'@

function Set-Status([string]$Text) { if ($script:UI) { $script:UI.TxtStatus.Text = $Text } }

function Invoke-Safely([scriptblock]$Action) {
    try { & $Action }
    catch { Write-AppLog "Error: $($_.Exception.Message) $($_.InvocationInfo.PositionMessage)"; [void](Show-AppMessage "Something went wrong:`n`n$($_.Exception.Message)") }
}

# ----- The page preview -----------------------------------------------------

function Show-Pages([string]$Prefix) {
    <# Draws the current puzzle of a tab (or its answers) as it will print, scaled so a whole page fits. #>
    $ui = $script:UI
    $host_ = $ui["${Prefix}Pages"]; $scroll = $ui["${Prefix}Scroll"]
    $host_.Children.Clear()
    $P = Get-TabPuzzle $Prefix
    if (-not $P) {
        $hint = switch ($Prefix) { 'Ws' { 'Type some words (or load a list) and press Make it.' } 'Db' { 'Add some dingbats from the bank, or press Random 12.' } default { 'Type some answers (or load a list) and press Scramble.' } }
        $t = New-Object Windows.Controls.TextBlock
        $t.Text = $hint; $t.Foreground = Get-Brush 'Soft'; $t.Margin = '20,60,20,0'; $t.FontSize = 15; $t.TextWrapping = 'Wrap'; $t.TextAlignment = 'Center'
        [void]$host_.Children.Add($t)
        return
    }
    $sz = Get-PageSize
    $h = $scroll.ActualHeight; if ($h -lt 200) { $h = 760 }
    $w = $scroll.ActualWidth; if ($w -lt 200) { $w = 800 }
    $scale = [Math]::Min(($h - 30) / $sz[1], ($w - 40) / $sz[0])
    $answers = [bool]$ui["${Prefix}ShowAnswers"].IsChecked
    foreach ($page in @(Get-PuzzlePages $P $answers)) {
        $shadow = New-Object Windows.Controls.Border
        $shadow.Margin = '0,0,0,16'; $shadow.Background = [Windows.Media.Brushes]::White
        $shadow.BorderBrush = Get-Brush 'Line'; $shadow.BorderThickness = 1
        $fx = New-Object Windows.Media.Effects.DropShadowEffect
        $fx.BlurRadius = 14; $fx.ShadowDepth = 2; $fx.Opacity = 0.18
        $shadow.Effect = $fx
        $page.LayoutTransform = New-Object Windows.Media.ScaleTransform $scale, $scale
        $shadow.Child = $page
        [void]$host_.Children.Add($shadow)
    }
}

function Request-Refresh([string]$Prefix) {
    <# Redraws a tab's page a moment after typing stops. #>
    $script:RefreshWanted[$Prefix] = $true
    $script:RefreshTimer.Stop(); $script:RefreshTimer.Start()
}

# ----- Each tab's puzzle ----------------------------------------------------

$script:Current = @{ Ws = $null; Db = $null; An = $null }   # the puzzle shown in each tab
$script:Dirty   = @{ Ws = $false; Db = $false; An = $false }
$script:Ids     = @{ Ws = $null; Db = $null; An = $null }
$script:Loading = $false

function Get-TabPuzzle([string]$Prefix) {
    <# The tab's puzzle with the title as it is now, or $null if there's nothing to show yet. #>
    $P = $script:Current[$Prefix]
    if (-not $P) { return $null }
    $P.Title = Get-TitleText $Prefix
    $P.Id = $script:Ids[$Prefix]
    if ($Prefix -eq 'An') { $P.ShowCount = [bool]$script:UI.AnShowCount.IsChecked; $P.ShowHints = [bool]$script:UI.AnShowHints.IsChecked }
    return $P
}

function Get-TitleText([string]$Prefix) {
    $t = $script:UI["${Prefix}Title"].Text.Trim()
    if ($t) { return $t }
    switch ($Prefix) { 'Ws' { 'Word search' } 'Db' { 'Dingbats' } default { 'Anagrams' } }
}

function Set-Dirty([string]$Prefix) { if (-not $script:Loading) { $script:Dirty[$Prefix] = $true } }

# ----- Word search ----------------------------------------------------------

function Invoke-WordSearch {
    $ui = $script:UI
    $words = @($ui.WsWords.Text -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if (-not $words.Count) { [void](Show-AppMessage 'Type some words to hide first, one a line, or pick a ready-made list and press Load.'); return }
    $size = [int]$ui.WsSize.SelectedItem
    $level = $ui.WsLevel.SelectedIndex
    $r = [PuzzleMakerCore.Puzzles]::MakeWordSearch([string[]]$words, $size, $level, (Get-Random -Maximum ([int]::MaxValue)))
    $script:Current.Ws = [ordered]@{
        Type = 'WordSearch'; Id = $script:Ids.Ws; Title = ''; Updated = ''; Words = $ui.WsWords.Text; Size = $size; Level = $level
        Rows = @($r.Rows); Skipped = @($r.Skipped)
        Placed = @($r.Placed | ForEach-Object { [pscustomobject]@{ Word = $_.Word; Display = $_.Display; Row = $_.Row; Col = $_.Col; DR = $_.DR; DC = $_.DC } })
    }
    $msg = "$($r.Placed.Count) word$(if ($r.Placed.Count -ne 1) { 's' }) hidden in a $size x $size grid."
    if ($r.Skipped.Count) { $msg += "`nWouldn't fit, so left off: $($r.Skipped -join ', '). A bigger grid or fewer words will help." }
    if ($r.Duplicates.Count) { $msg += "`nIn the list twice (hidden once): $($r.Duplicates -join ', ')." }
    if ($r.NoLetters.Count) { $msg += "`nToo short to hide: $($r.NoLetters -join ', ')." }
    $ui.WsReport.Text = $msg
    $ui.WsReport.Foreground = Get-Brush $(if ($r.Skipped.Count) { 'Warn' } else { 'Soft' })
    $ui.WsShuffle.IsEnabled = $true
    Set-Dirty 'Ws'
    Show-Pages 'Ws'
    Set-Status "Made a word search: $($r.Placed.Count) words."
}

# ----- Dingbats -------------------------------------------------------------

function New-BankRow($D) {
    <# A row in the bank or puzzle list: a small picture of the dingbat and its answer. #>
    $dock = New-Object Windows.Controls.DockPanel
    $pic = New-Object Windows.Controls.Border
    $pic.Width = 104; $pic.Height = 58; $pic.Background = [Windows.Media.Brushes]::White; $pic.CornerRadius = 4; $pic.Margin = '0,0,10,0'
    $pic.Child = New-DingbatFit $D 96 52
    [Windows.Controls.DockPanel]::SetDock($pic, 'Left'); [void]$dock.Children.Add($pic)
    $sp = New-Object Windows.Controls.StackPanel; $sp.VerticalAlignment = 'Center'
    $a = New-Object Windows.Controls.TextBlock; $a.Text = $D.Answer; $a.TextWrapping = 'Wrap'; $a.FontWeight = 'SemiBold'; $a.Foreground = Get-Brush 'Ink'
    [void]$sp.Children.Add($a)
    $l = New-Object Windows.Controls.TextBlock
    $l.Text = $script:DingbatLayouts[$D.Layout].Name + $(if ($D.Group) { "  ·  $($D.Group)" } else { '' }) + $(if ($D.Mine) { '  ·  yours' } else { '' })
    $l.Foreground = Get-Brush 'Soft'; $l.FontSize = 12; $l.TextWrapping = 'Wrap'
    [void]$sp.Children.Add($l)
    [void]$dock.Children.Add($sp)
    $dock.Tag = $D
    return $dock
}

function Show-Bank {
    $ui = $script:UI
    $q = $ui.DbSearch.Text.Trim()
    $ui.DbBank.Items.Clear()
    $n = 0
    foreach ($d in $script:Bank) {
        if ($q -and "$($d.Answer) $($d.Text) $($d.Text2) $($d.Group)" -notlike "*$q*") { continue }
        [void]$ui.DbBank.Items.Add((New-BankRow $d)); $n++
    }
    $ui.DbBankLabel.Text = if ($q) { "The bank: $n of $($script:Bank.Count) found" } else { "The bank: $($script:Bank.Count) dingbats" }
}

function Show-DingbatItems([int]$Select = -1) {
    $ui = $script:UI
    $ui.DbItems.Items.Clear()
    $items = @(if ($script:Current.Db) { $script:Current.Db.Items })
    $i = 0
    foreach ($d in $items) {
        $row = New-BankRow $d
        $num = New-Object Windows.Controls.TextBlock
        $num.Text = "$(++$i)"; $num.Width = 26; $num.VerticalAlignment = 'Center'; $num.Foreground = Get-Brush 'Accent'; $num.FontWeight = 'SemiBold'
        $row.Children.Insert(0, $num); [Windows.Controls.DockPanel]::SetDock($num, 'Left')
        [void]$ui.DbItems.Items.Add($row)
    }
    $ui.DbCount.Text = "In this puzzle: $($items.Count)"
    if ($Select -ge 0 -and $Select -lt $ui.DbItems.Items.Count) { $ui.DbItems.SelectedIndex = $Select }
    Show-Pages 'Db'
}

function Add-ToDingbatPuzzle([object[]]$List) {
    if (-not $List.Count) { return }
    if (-not $script:Current.Db) { $script:Current.Db = [ordered]@{ Type = 'Dingbats'; Id = $script:Ids.Db; Title = ''; Updated = ''; Items = @() } }
    $script:Current.Db.Items = @($script:Current.Db.Items) + @($List | ForEach-Object { New-Dingbat $_.Layout $_.Text $_.Text2 $_.N $_.Answer $false })
    Set-Dirty 'Db'
    Show-DingbatItems ($script:Current.Db.Items.Count - 1)
    Set-Status "Added $($List.Count) dingbat$(if ($List.Count -ne 1) { 's' }). The puzzle has $($script:Current.Db.Items.Count)."
}

function Get-OwnDingbat {
    $ui = $script:UI
    $layout = @($script:DingbatLayouts.Keys)[[Math]::Max(0, $ui.DbLayout.SelectedIndex)]
    return (New-Dingbat $layout $ui.DbText.Text.Trim() $ui.DbText2.Text.Trim() ([int]$ui.DbTimes.SelectedItem) $ui.DbAnswer.Text.Trim() $true)
}

function Update-OwnDingbat {
    $ui = $script:UI
    $d = Get-OwnDingbat
    $lay = $script:DingbatLayouts[$d.Layout]
    $ui.DbLayoutHelp.Text = $lay.Help
    $ui.DbText2Box.IsEnabled = $lay.Uses2
    $ui.DbTimesBox.Visibility = if ($d.Layout -eq 'Repeated') { 'Visible' } else { 'Collapsed' }
    $ui.DbOwnPreview.Content = if ($d.Text -or $d.Text2) { New-DingbatFit $d 315 92 } else { $null }
}

function Test-OwnDingbat($D) {
    if (-not ($D.Text -or ($D.Text2 -and $script:DingbatLayouts[$D.Layout].Uses2))) { [void](Show-AppMessage 'Type the words for your dingbat first.'); return $false }
    if (-not $D.Answer) { [void](Show-AppMessage 'Type the answer too, so it can go on the answer sheet.'); return $false }
    return $true
}

# ----- Anagrams -------------------------------------------------------------

function Invoke-Anagram {
    $ui = $script:UI
    $items = New-Object Collections.Generic.List[object]
    $stuck = New-Object Collections.Generic.List[string]
    foreach ($line in @($ui.AnList.Text -split "`r?`n")) {
        if (-not $line.Trim()) { continue }
        $k = $line.IndexOf(':')
        $ans = if ($k -ge 0) { $line.Substring(0, $k).Trim() } else { $line.Trim() }
        $hint = if ($k -ge 0) { $line.Substring($k + 1).Trim() } else { '' }
        if (-not $ans) { continue }
        if (-not [PuzzleMakerCore.Puzzles]::CanScramble($ans)) { $stuck.Add($ans) }
        $scr = [PuzzleMakerCore.Puzzles]::Scramble($ans, [bool]$ui.AnKeepSpaces.IsChecked, (Get-Random -Maximum ([int]::MaxValue)))
        $items.Add([pscustomobject]@{ Answer = $ans; Hint = $hint; Scrambled = $scr })
    }
    if (-not $items.Count) { [void](Show-AppMessage 'Type some answers first, one a line, or pick a ready-made list and press Load.'); return }
    $script:Current.An = [ordered]@{
        Type = 'Anagrams'; Id = $script:Ids.An; Title = ''; Updated = ''; ListText = $ui.AnList.Text
        KeepSpaces = [bool]$ui.AnKeepSpaces.IsChecked; ShowCount = [bool]$ui.AnShowCount.IsChecked; ShowHints = [bool]$ui.AnShowHints.IsChecked
        Items = $items.ToArray()
    }
    $msg = "$($items.Count) answer$(if ($items.Count -ne 1) { 's' }) scrambled."
    if ($stuck.Count) { $msg += "`nCan't be jumbled (every letter the same): $($stuck -join ', ')." }
    $ui.AnReport.Text = $msg
    $ui.AnReport.Foreground = Get-Brush $(if ($stuck.Count) { 'Warn' } else { 'Soft' })
    $ui.AnShuffle.IsEnabled = $true
    Set-Dirty 'An'
    Show-Pages 'An'
    Set-Status "Scrambled $($items.Count) anagrams."
}

# ----- New, save, open ------------------------------------------------------

function Get-TabPrefix {
    switch ($script:UI.Tabs.SelectedIndex) { 0 { 'Ws' } 1 { 'Db' } 2 { 'An' } default { $null } }
}

function Clear-Tab([string]$Prefix) {
    $ui = $script:UI
    $script:Loading = $true
    try {
        $script:Current[$Prefix] = $null; $script:Ids[$Prefix] = $null
        $ui["${Prefix}Title"].Text = ''
        $ui["${Prefix}ShowPuzzle"].IsChecked = $true
        switch ($Prefix) {
            'Ws' { $ui.WsWords.Text = ''; $ui.WsReport.Text = ''; $ui.WsShuffle.IsEnabled = $false }
            'Db' { Show-DingbatItems }
            'An' { $ui.AnList.Text = ''; $ui.AnReport.Text = ''; $ui.AnShuffle.IsEnabled = $false }
        }
    } finally { $script:Loading = $false }
    $script:Dirty[$Prefix] = $false
    Show-Pages $Prefix
}

function Confirm-Discard([string]$Prefix) {
    <# $true if it's fine to replace the tab's puzzle (saved, empty, or the user says so). #>
    if (-not $script:Dirty[$Prefix] -or -not $script:Current[$Prefix]) { return $true }
    $a = Show-AppMessage "Save '$(Get-TitleText $Prefix)' in My puzzles first?" -YesText 'Save it' -NoText "Don't save" -CancelText 'Cancel'
    if ($a -eq 'Cancel') { return $false }
    if ($a -eq 'Yes') { Save-Tab $Prefix }
    return $true
}

function Save-Tab([string]$Prefix) {
    $P = Get-TabPuzzle $Prefix
    if (-not $P) { [void](Show-AppMessage 'There is nothing to save yet: make the puzzle first.'); return }
    if ($Prefix -eq 'Ws') { $P.Words = $script:UI.WsWords.Text }
    if ($Prefix -eq 'An') { $P.ListText = $script:UI.AnList.Text }
    Save-Puzzle $P
    $script:Ids[$Prefix] = $P.Id
    $script:Dirty[$Prefix] = $false
    Show-MyPuzzles
    Set-Status "Saved '$($P.Title)' in My puzzles."
}

function Open-Puzzle($Entry) {
    $j = $Entry.Data
    $prefix = switch ($j.Type) { 'WordSearch' { 'Ws' } 'Dingbats' { 'Db' } default { 'An' } }
    if (-not (Confirm-Discard $prefix)) { return }
    $ui = $script:UI
    $script:Loading = $true
    try {
        $ui["${prefix}Title"].Text = [string]$j.Title
        $ui["${prefix}ShowPuzzle"].IsChecked = $true
        switch ($prefix) {
            'Ws' {
                $ui.WsWords.Text = [string]$j.Words
                $ui.WsSize.SelectedItem = [int]$j.Size
                $ui.WsLevel.SelectedIndex = [int]$j.Level
                $script:Current.Ws = [ordered]@{ Type = 'WordSearch'; Id = $j.Id; Title = ''; Updated = ''; Words = [string]$j.Words; Size = [int]$j.Size; Level = [int]$j.Level
                    Rows = @($j.Rows | ForEach-Object { [string]$_ }); Skipped = @($j.Skipped)
                    Placed = @($j.Placed | Where-Object { $_ } | ForEach-Object { [pscustomobject]@{ Word = [string]$_.Word; Display = [string]$_.Display; Row = [int]$_.Row; Col = [int]$_.Col; DR = [int]$_.DR; DC = [int]$_.DC } }) }
                $ui.WsReport.Text = "$(@($j.Placed).Count) words in a $($j.Size) x $($j.Size) grid."
                $ui.WsReport.Foreground = Get-Brush 'Soft'
                $ui.WsShuffle.IsEnabled = $true
            }
            'Db' {
                $script:Current.Db = [ordered]@{ Type = 'Dingbats'; Id = $j.Id; Title = ''; Updated = ''
                    Items = @($j.Items | Where-Object { $_ } | ForEach-Object { New-Dingbat "$($_.Layout)" "$($_.Text)" "$($_.Text2)" ([int]("0$($_.N)")) "$($_.Answer)" }) }
            }
            'An' {
                $ui.AnList.Text = [string]$j.ListText
                $ui.AnKeepSpaces.IsChecked = [bool]$j.KeepSpaces; $ui.AnShowCount.IsChecked = [bool]$j.ShowCount; $ui.AnShowHints.IsChecked = [bool]$j.ShowHints
                $script:Current.An = [ordered]@{ Type = 'Anagrams'; Id = $j.Id; Title = ''; Updated = ''; ListText = [string]$j.ListText
                    KeepSpaces = [bool]$j.KeepSpaces; ShowCount = [bool]$j.ShowCount; ShowHints = [bool]$j.ShowHints
                    Items = @($j.Items | Where-Object { $_ } | ForEach-Object { [pscustomobject]@{ Answer = [string]$_.Answer; Hint = [string]$_.Hint; Scrambled = [string]$_.Scrambled } }) }
                $ui.AnReport.Text = "$(@($j.Items).Count) anagrams."
                $ui.AnReport.Foreground = Get-Brush 'Soft'
                $ui.AnShuffle.IsEnabled = $true
            }
        }
        $script:Ids[$prefix] = [string]$j.Id
    } finally { $script:Loading = $false }
    $script:Dirty[$prefix] = $false
    $ui.Tabs.SelectedIndex = @{ Ws = 0; Db = 1; An = 2 }[$prefix]
    if ($prefix -eq 'Db') { Show-DingbatItems } else { Show-Pages $prefix }
    Set-Status "Opened '$($j.Title)'."
}

function Show-MyPuzzles {
    $ui = $script:UI
    $all = @(Get-SavedPuzzle)
    $q = $ui.MpSearch.Text.Trim()
    $shown = @($all | Where-Object { -not $q -or "$($_.Title) $($_.Kind)" -like "*$q*" })
    $ui.MpList.ItemsSource = $shown
    $ui.MpEmpty.Text = if (-not $all.Count) { "Nothing saved yet. Make a puzzle in one of the other tabs and press Save: it's kept here to open again." }
                       elseif ($q) { "$($shown.Count) of $($all.Count) saved puzzles." } else { "$($all.Count) saved puzzle$(if ($all.Count -ne 1) { 's' }), newest first. Double-click one to open it." }
}

function Invoke-WordSave([string]$Prefix) {
    $P = Get-TabPuzzle $Prefix
    if (-not $P) { [void](Show-AppMessage 'Make the puzzle first, then save it to Word.'); return }
    $dir = Save-PuzzleWord $P
    if (-not $dir) { return }
    Set-Status "Saved '$($P.Title)' to Word in $dir"
    if (Show-AppMessage "Saved two Word files, the puzzle and its answers, in:`n$dir" -YesText 'Open the folder' -NoText 'OK') { Start-Process explorer.exe -ArgumentList "`"$dir`"" }
}

function Invoke-Print([string]$Prefix, [Windows.Controls.Button]$Button) {
    $P = Get-TabPuzzle $Prefix
    if (-not $P) { [void](Show-AppMessage 'Make the puzzle first, then print it.'); return }
    $menu = New-Object Windows.Controls.ContextMenu
    foreach ($pair in @(@('Both', 'The puzzle and the answers'), @('Puzzle', 'Just the puzzle'), @('Answers', 'Just the answers'))) {
        $mi = New-Object Windows.Controls.MenuItem
        $mi.Header = $pair[1]; $mi.Tag = $pair[0]
        $mi.Add_Click({ $w = $this.Tag; Invoke-Safely { Invoke-PrintPuzzle (Get-TabPuzzle (Get-TabPrefix)) $w } })
        [void]$menu.Items.Add($mi)
    }
    $menu.PlacementTarget = $Button; $menu.Placement = 'Bottom'; $menu.IsOpen = $true
}

# ----- Settings -------------------------------------------------------------

$script:SettingsXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="630" SizeToContent="Height" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="14" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <StackPanel Margin="22,14,22,18">
    <TextBlock Style="{StaticResource Section}" Margin="0,4,0,4" Text="Word sheets"/>
    <TextBlock Foreground="{Soft}" TextWrapping="Wrap" Text="Save to Word puts each puzzle in a folder of its own inside this one."/>
    <DockPanel Margin="0,8,0,0">
      <Button x:Name="SetPick" DockPanel.Dock="Right" Content="Choose..." Margin="8,0,0,0"/>
      <TextBox x:Name="SetFolder" Style="{StaticResource ClearBox}" ToolTip="Blank: you'll be asked the first time you save to Word"/>
    </DockPanel>
    <TextBlock Style="{StaticResource Label}" Text="Paper"/>
    <ComboBox x:Name="SetPaper"><ComboBoxItem Content="A4"/><ComboBoxItem Content="US Letter"/></ComboBox>
    <TextBlock Style="{StaticResource Section}" Text="Look"/>
    <ComboBox x:Name="SetLook"><ComboBoxItem Content="Light"/><ComboBoxItem Content="Dark"/><ComboBoxItem Content="The same as Windows"/></ComboBox>
    <TextBlock Foreground="{Soft}" Margin="0,6,0,0" TextWrapping="Wrap" Text="A new look is used the next time Puzzle Maker starts."/>
    <DockPanel Margin="0,20,0,0">
      <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
        <Button x:Name="SetSave" Style="{StaticResource Accent}" Content="Save" MinWidth="84"/>
        <Button x:Name="SetClose" Content="Close" MinWidth="84" Margin="0" IsCancel="True"/>
      </StackPanel>
      <TextBlock x:Name="SetSaved" VerticalAlignment="Center" Foreground="{Good}"/>
    </DockPanel>
  </StackPanel>
</Window>
'@

function Show-Settings {
    $w = New-XamlWindow $script:SettingsXaml $script:Window
    $w.Title = 'Settings'
    $f = $w.FindName('SetFolder'); $paper = $w.FindName('SetPaper'); $look = $w.FindName('SetLook'); $saved = $w.FindName('SetSaved')
    $f.Text = [string]$script:Settings.OutputFolder
    $paper.SelectedIndex = if ($script:Settings.Paper -eq 'Letter') { 1 } else { 0 }
    $look.SelectedIndex = switch ($script:Settings.Look) { 'Light' { 0 } 'Dark' { 1 } default { 2 } }
    $w.FindName('SetPick').Add_Click({ $p = Select-Folder 'Where should Word sheets go?' $f.Text; if ($p) { $f.Text = $p } })
    $f.Add_TextChanged({ $saved.Text = '' })
    $paper.Add_SelectionChanged({ $saved.Text = '' })
    $look.Add_SelectionChanged({ $saved.Text = '' })
    $w.FindName('SetSave').Add_Click({
            $t = $f.Text.Trim()
            if ($t -and -not (Test-Path -LiteralPath $t -PathType Container)) { $saved.Foreground = Get-Brush 'Bad'; $saved.Text = "That folder isn't there."; return }
            $oldPaper = $script:Settings.Paper
            $script:Settings.OutputFolder = $t
            $script:Settings.Paper = @('A4', 'Letter')[$paper.SelectedIndex]
            $script:Settings.Look = @('Light', 'Dark', 'System')[$look.SelectedIndex]
            Save-AppSetting
            $saved.Foreground = Get-Brush 'Good'; $saved.Text = 'Saved.'
            if ($oldPaper -ne $script:Settings.Paper) { foreach ($p in 'Ws', 'Db', 'An') { Show-Pages $p } }
        })
    $w.FindName('SetClose').Add_Click({ [Windows.Window]::GetWindow($this).Close() })
    [void]$w.ShowDialog()
}
#endregion WINDOW

# ---------------------------------------------------------------------------
#  Start
# ---------------------------------------------------------------------------
try {
    # The page parts of each puzzle tab are the same; fill them in before the window is made.
    $xaml = $mainXaml
    foreach ($p in 'Ws', 'Db', 'An') { $xaml = $xaml.Replace("<ContentControl Grid.Column=""$(if ($p -eq 'Db') { 4 } else { 2 })"" x:Name=""${p}Right""/>", "<ContentControl Grid.Column=""$(if ($p -eq 'Db') { 4 } else { 2 })"">$(Get-PreviewXaml $p)</ContentControl>") }
    $window = New-XamlWindow $xaml
    $script:Window = $window
    $window.Title = "$script:AppName v$script:AppVersion"   # name and version, so the title bar always shows which build is running
    if ($script:AppIcon) { $window.Icon = $script:AppIcon }
    Set-TitleBar $window
    # The window's size and place from last time, if it still fits on the screens.
    $saved = @("$($script:Settings.Window)" -split ',' | Where-Object { $_ -ne '' })
    if ($saved.Count -ge 4) {
        $l = [double]$saved[0]; $tp = [double]$saved[1]; $wd = [double]$saved[2]; $ht = [double]$saved[3]
        $vs = [Windows.SystemParameters]::VirtualScreenWidth; $vh = [Windows.SystemParameters]::VirtualScreenHeight
        $vl = [Windows.SystemParameters]::VirtualScreenLeft; $vt = [Windows.SystemParameters]::VirtualScreenTop
        # v1.00 made the windows bigger: a size saved before that grows to the new size once (never past the screen).
        if ($script:Settings.SizeVersion -ne '2') {
            $area = [Windows.SystemParameters]::WorkArea
            $wd = [Math]::Max($wd, [Math]::Min($area.Width, 1540)); $ht = [Math]::Max($ht, [Math]::Min($area.Height, 1030))
            if ($l + $wd -gt $area.Right) { $l = [Math]::Max($area.Left, $area.Right - $wd) }
            if ($tp + $ht -gt $area.Bottom) { $tp = [Math]::Max($area.Top, $area.Bottom - $ht) }
        }
        if ($wd -ge $window.MinWidth -and $ht -ge $window.MinHeight -and $l -ge $vl - 50 -and $tp -ge $vt - 50 -and $l + 200 -le $vl + $vs -and $tp + 100 -le $vt + $vh) {
            $window.WindowStartupLocation = 'Manual'; $window.Left = $l; $window.Top = $tp; $window.Width = $wd; $window.Height = $ht
            if ($saved.Count -ge 5 -and $saved[4] -eq '1') { $window.WindowState = 'Maximized' }
        }
    }
    if ($window.WindowStartupLocation -ne 'Manual') {
        $area = [Windows.SystemParameters]::WorkArea
        $window.Width = [Math]::Min($area.Width, 1540); $window.Height = [Math]::Min($area.Height, 1030)
    }

    $ui = @{}
    foreach ($n in 'Logo', 'BtnSettings', 'BtnHelp', 'BtnAbout', 'TxtStatus', 'Tabs',
        'WsTitle', 'WsLoad', 'WsTheme', 'WsWords', 'WsSize', 'WsLevel', 'WsMake', 'WsShuffle', 'WsReport',
        'DbTitle', 'DbBankLabel', 'DbSearch', 'DbAdd', 'DbRandom', 'DbForget', 'DbBank', 'DbCount', 'DbItems', 'DbUp', 'DbDown', 'DbRemove', 'DbClearAll',
        'DbLayout', 'DbLayoutHelp', 'DbText', 'DbText2', 'DbText2Box', 'DbTimesBox', 'DbTimes', 'DbAnswer', 'DbOwnPreview', 'DbOwnAdd', 'DbOwnKeep',
        'AnTitle', 'AnLoad', 'AnTheme', 'AnList', 'AnKeepSpaces', 'AnShowCount', 'AnShowHints', 'AnMake', 'AnShuffle', 'AnReport',
        'MpOpen', 'MpDelete', 'MpFolder', 'MpSearch', 'MpEmpty', 'MpList') { $ui[$n] = $window.FindName($n) }
    foreach ($p in 'Ws', 'Db', 'An') { foreach ($n in 'ShowPuzzle', 'ShowAnswers', 'New', 'Save', 'Word', 'Print', 'Scroll', 'Pages') { $ui["$p$n"] = $window.FindName("$p$n") } }
    $script:UI = $ui
    $ui.Logo.Source = Get-AssetImage 'Puzzle-Maker.png'

    # Lists and choices.
    # A-Z, so the long lists are easy to look through (typing a letter jumps to it).
    foreach ($k in @($script:WordLists.Keys | Sort-Object)) { [void]$ui.WsTheme.Items.Add($k) }
    $ui.WsTheme.SelectedIndex = 0
    foreach ($k in @($script:AnagramLists.Keys | Sort-Object)) { [void]$ui.AnTheme.Items.Add($k) }
    $ui.AnTheme.SelectedIndex = 0
    foreach ($c in $ui.WsTheme, $ui.AnTheme) { $c.MaxDropDownHeight = 520; $c.IsTextSearchEnabled = $true }
    foreach ($s in 8..20) { [void]$ui.WsSize.Items.Add($s) }
    $ui.WsSize.SelectedItem = 15
    $ui.WsLevel.SelectedIndex = 1
    foreach ($k in $script:DingbatLayouts.Keys) { [void]$ui.DbLayout.Items.Add($script:DingbatLayouts[$k].Name) }
    $ui.DbLayout.SelectedIndex = 0
    foreach ($s in 2..9) { [void]$ui.DbTimes.Items.Add($s) }
    $ui.DbTimes.SelectedItem = 3
    $script:Bank = Get-DingbatBank
    Show-Bank

    # Redraw a page a moment after typing stops.
    $script:RefreshWanted = @{}
    $script:RefreshTimer = New-Object Windows.Threading.DispatcherTimer
    $script:RefreshTimer.Interval = [TimeSpan]::FromMilliseconds(350)
    $script:RefreshTimer.Add_Tick({ $script:RefreshTimer.Stop(); foreach ($p in @($script:RefreshWanted.Keys)) { Invoke-Safely { Show-Pages $p } }; $script:RefreshWanted.Clear() })

    # ----- Word search
    $ui.WsLoad.Add_Click({
            $words = ($script:WordLists[[string]$ui.WsTheme.SelectedItem] -split ' ' | ForEach-Object { $_.Replace('_', ' ') }) -join "`r`n"
            if ($ui.WsWords.Text.Trim()) {
                $a = Show-AppMessage 'Put the ready-made words in place of the ones in the box, or add them to the end?' -YesText 'Replace them' -NoText 'Add to them' -CancelText 'Cancel'
                if ($a -eq 'Cancel') { return }
                if ($a -eq 'No') { $words = $ui.WsWords.Text.TrimEnd() + "`r`n" + $words }
            }
            $ui.WsWords.Text = $words
            if (-not $ui.WsTitle.Text.Trim()) { $ui.WsTitle.Text = "$([string]$ui.WsTheme.SelectedItem) word search" }
        })
    $ui.WsMake.Add_Click({ Invoke-Safely { Invoke-WordSearch } })
    $ui.WsShuffle.Add_Click({ Invoke-Safely { Invoke-WordSearch } })
    $ui.WsWords.Add_TextChanged({ Set-Dirty 'Ws' })

    # ----- Dingbats
    $ui.DbSearch.Add_TextChanged({ Show-Bank })
    $ui.DbBank.Add_SelectionChanged({ $ui.DbForget.IsEnabled = [bool](@($ui.DbBank.SelectedItems | Where-Object { $_.Tag.Mine }).Count) })
    $ui.DbAdd.Add_Click({
            $pick = @($ui.DbBank.SelectedItems | ForEach-Object { $_.Tag })
            if (-not $pick.Count) { [void](Show-AppMessage 'Pick one or more dingbats in the bank first (Ctrl+click picks more than one), or double-click one.'); return }
            Invoke-Safely { Add-ToDingbatPuzzle $pick }
        })
    $ui.DbBank.Add_MouseDoubleClick({ param($s, $e) $it = $ui.DbBank.SelectedItem; if ($it) { Invoke-Safely { Add-ToDingbatPuzzle @($it.Tag) } } })
    $ui.DbRandom.Add_Click({
            Invoke-Safely {
                if ($script:Current.Db -and @($script:Current.Db.Items).Count -and -not (Show-AppMessage 'Swap the dingbats in this puzzle for 12 picked at random?' -YesText 'Swap them' -NoText 'Cancel')) { return }
                if ($script:Current.Db) { $script:Current.Db.Items = @() }
                Add-ToDingbatPuzzle @($script:Bank | Get-Random -Count ([Math]::Min(12, $script:Bank.Count)))
            }
        })
    $ui.DbForget.Add_Click({
            $mine = @($ui.DbBank.SelectedItems | ForEach-Object { $_.Tag } | Where-Object { $_.Mine })
            if (-not $mine.Count) { return }
            if (-not (Show-AppMessage "Take $($mine.Count) of your dingbats out of the bank? (Any puzzle that has them keeps them.)" -YesText 'Remove' -NoText 'Cancel')) { return }
            Invoke-Safely {
                $keep = @(Read-MyDingbat | Where-Object { $d = $_; -not @($mine | Where-Object { $_.Layout -eq $d.Layout -and $_.Text -eq $d.Text -and $_.Text2 -eq $d.Text2 -and $_.Answer -eq $d.Answer -and $_.N -eq $d.N }).Count })
                Save-MyDingbat $keep
                $script:Bank = Get-DingbatBank; Show-Bank
                Set-Status 'Removed from your bank.'
            }
        })
    $ui.DbItems.Add_MouseDoubleClick({ $ui.DbRemove.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Button]::ClickEvent))) })
    $ui.DbUp.Add_Click({
            $i = $ui.DbItems.SelectedIndex
            if ($i -lt 1) { return }
            $l = [Collections.ArrayList]@($script:Current.Db.Items); $x = $l[$i]; $l.RemoveAt($i); $l.Insert($i - 1, $x)
            $script:Current.Db.Items = $l.ToArray(); Set-Dirty 'Db'; Show-DingbatItems ($i - 1)
        })
    $ui.DbDown.Add_Click({
            $i = $ui.DbItems.SelectedIndex
            if ($i -lt 0 -or $i -ge $ui.DbItems.Items.Count - 1) { return }
            $l = [Collections.ArrayList]@($script:Current.Db.Items); $x = $l[$i]; $l.RemoveAt($i); $l.Insert($i + 1, $x)
            $script:Current.Db.Items = $l.ToArray(); Set-Dirty 'Db'; Show-DingbatItems ($i + 1)
        })
    $ui.DbRemove.Add_Click({
            $i = $ui.DbItems.SelectedIndex
            if ($i -lt 0) { return }
            $l = [Collections.ArrayList]@($script:Current.Db.Items); $l.RemoveAt($i)
            $script:Current.Db.Items = $l.ToArray(); Set-Dirty 'Db'; Show-DingbatItems ([Math]::Min($i, $l.Count - 1))
        })
    $ui.DbClearAll.Add_Click({
            if (-not $script:Current.Db -or -not @($script:Current.Db.Items).Count) { return }
            if (-not (Show-AppMessage 'Take every dingbat out of this puzzle?' -YesText 'Clear all' -NoText 'Cancel')) { return }
            $script:Current.Db.Items = @(); Set-Dirty 'Db'; Show-DingbatItems
        })
    foreach ($c in $ui.DbText, $ui.DbText2, $ui.DbAnswer) { $c.Add_TextChanged({ Invoke-Safely { Update-OwnDingbat } }) }
    $ui.DbLayout.Add_SelectionChanged({ Invoke-Safely { Update-OwnDingbat } })
    $ui.DbTimes.Add_SelectionChanged({ Invoke-Safely { Update-OwnDingbat } })
    $ui.DbOwnAdd.Add_Click({ $d = Get-OwnDingbat; if (Test-OwnDingbat $d) { Invoke-Safely { Add-ToDingbatPuzzle @($d) } } })
    $ui.DbOwnKeep.Add_Click({
            $d = Get-OwnDingbat
            if (-not (Test-OwnDingbat $d)) { return }
            Invoke-Safely {
                Save-MyDingbat (@(Read-MyDingbat) + @($d))
                $script:Bank = Get-DingbatBank; Show-Bank
                Set-Status "Kept '$($d.Answer)' in your bank."
            }
        })
    Update-OwnDingbat

    # ----- Anagrams
    $ui.AnLoad.Add_Click({
            $list = ($script:AnagramLists[[string]$ui.AnTheme.SelectedItem] -split '\|') -join "`r`n"
            if ($ui.AnList.Text.Trim()) {
                $a = Show-AppMessage 'Put the ready-made answers in place of the ones in the box, or add them to the end?' -YesText 'Replace them' -NoText 'Add to them' -CancelText 'Cancel'
                if ($a -eq 'Cancel') { return }
                if ($a -eq 'No') { $list = $ui.AnList.Text.TrimEnd() + "`r`n" + $list }
            }
            $ui.AnList.Text = $list
            if (-not $ui.AnTitle.Text.Trim()) { $ui.AnTitle.Text = "$([string]$ui.AnTheme.SelectedItem) anagrams" }
        })
    $ui.AnMake.Add_Click({ Invoke-Safely { Invoke-Anagram } })
    $ui.AnShuffle.Add_Click({ Invoke-Safely { Invoke-Anagram } })
    $ui.AnList.Add_TextChanged({ Set-Dirty 'An' })
    foreach ($c in $ui.AnShowCount, $ui.AnShowHints) { $c.Add_Click({ Set-Dirty 'An'; Invoke-Safely { Show-Pages 'An' } }) }

    # ----- The parts every puzzle tab has
    foreach ($p in 'Ws', 'Db', 'An') {
        $ui["${p}Title"].Tag = $p
        $ui["${p}Title"].Add_TextChanged({ Set-Dirty $this.Tag; Request-Refresh $this.Tag })
        foreach ($n in 'ShowPuzzle', 'ShowAnswers') { $ui["$p$n"].Tag = $p; $ui["$p$n"].Add_Checked({ Invoke-Safely { Show-Pages $this.Tag } }) }
        $ui["${p}New"].Tag = $p; $ui["${p}New"].Add_Click({ $x = $this.Tag; if (Confirm-Discard $x) { Clear-Tab $x; Set-Status 'Started a new puzzle.' } })
        $ui["${p}Save"].Tag = $p; $ui["${p}Save"].Add_Click({ $x = $this.Tag; Invoke-Safely { Save-Tab $x } })
        $ui["${p}Word"].Tag = $p; $ui["${p}Word"].Add_Click({ $x = $this.Tag; Invoke-Safely { Invoke-WordSave $x } })
        $ui["${p}Print"].Tag = $p; $ui["${p}Print"].Add_Click({ $x = $this.Tag; $b = $this; Invoke-Safely { Invoke-Print $x $b } })
        $ui["${p}Scroll"].Tag = $p
        $ui["${p}Scroll"].Add_SizeChanged({ param($s, $e) if ([Math]::Abs($e.NewSize.Height - $e.PreviousSize.Height) -gt 4 -or [Math]::Abs($e.NewSize.Width - $e.PreviousSize.Width) -gt 4) { Request-Refresh $s.Tag } })
    }

    # ----- My puzzles
    $ui.MpSearch.Add_TextChanged({ Show-MyPuzzles })
    $ui.MpList.Add_SelectionChanged({ $on = [bool]$ui.MpList.SelectedItem; $ui.MpOpen.IsEnabled = $on; $ui.MpDelete.IsEnabled = $on })
    $ui.MpOpen.Add_Click({ $it = $ui.MpList.SelectedItem; if ($it) { Invoke-Safely { Open-Puzzle $it } } })
    $ui.MpList.Add_MouseDoubleClick({ $it = $ui.MpList.SelectedItem; if ($it) { Invoke-Safely { Open-Puzzle $it } } })
    $ui.MpDelete.Add_Click({
            $it = $ui.MpList.SelectedItem
            if (-not $it) { return }
            if (-not (Show-AppMessage "Delete '$($it.Title)' from My puzzles? It goes to the Recycle Bin. (Word sheets you saved stay where they are.)" -YesText 'Delete' -NoText 'Cancel')) { return }
            Invoke-Safely {
                [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($it.Path, 'OnlyErrorDialogs', 'SendToRecycleBin')
                foreach ($p in 'Ws', 'Db', 'An') { if ($script:Ids[$p] -and $script:Ids[$p] -eq [string]$it.Data.Id) { $script:Ids[$p] = $null; $script:Dirty[$p] = $true } }
                Show-MyPuzzles
                Set-Status "Deleted '$($it.Title)' (it's in the Recycle Bin)."
            }
        })
    $ui.MpFolder.Add_Click({
            $f = [string]$script:Settings.OutputFolder
            if ($f -and (Test-Path -LiteralPath $f)) { Start-Process explorer.exe -ArgumentList "`"$f`"" }
            else { [void](Show-AppMessage 'No folder for Word sheets yet: it is chosen the first time you press Save to Word, or in Settings.') }
        })
    Show-MyPuzzles

    # ----- Top bar, keys, closing
    $ui.BtnSettings.Add_Click({ Invoke-Safely { Show-Settings } })
    $ui.BtnHelp.Add_Click({ Show-Help })
    $ui.BtnAbout.Add_Click({ Show-About $window })
    $ui.Tabs.SelectedIndex = [Math]::Min(3, [Math]::Max(0, [int]("0$($script:Settings.LastTab)")))
    $ui.Tabs.Add_SelectionChanged({ param($s, $e) if ($e.OriginalSource -eq $ui.Tabs -and $ui.Tabs.SelectedIndex -eq 3) { Show-MyPuzzles } })
    $window.Add_PreviewKeyDown({
            param($s, $e)
            $ctrl = ([Windows.Input.Keyboard]::Modifiers -band [Windows.Input.ModifierKeys]::Control)
            $p = Get-TabPrefix
            if ($e.Key -eq 'F1') { $e.Handled = $true; Show-Help }
            elseif ($ctrl -and $e.Key -eq 'S' -and $p) { $e.Handled = $true; Invoke-Safely { Save-Tab $p } }
            elseif ($ctrl -and $e.Key -eq 'P' -and $p) { $e.Handled = $true; Invoke-Safely { Invoke-Print $p $ui["${p}Print"] } }
        })
    $window.Add_Closing({
            param($s, $e)
            $open = @('Ws', 'Db', 'An' | Where-Object { $script:Dirty[$_] -and $script:Current[$_] })
            if ($open.Count) {
                $names = ($open | ForEach-Object { "'$(Get-TitleText $_)'" }) -join ', '
                $a = Show-AppMessage "Save $names in My puzzles before closing?" -YesText 'Save and close' -NoText "Close, don't save" -CancelText 'Cancel'
                if ($a -eq 'Cancel') { $e.Cancel = $true; return }
                if ($a -eq 'Yes') { foreach ($p in $open) { Invoke-Safely { Save-Tab $p } } }
            }
            $b = $window.RestoreBounds
            if ($b.Width -gt 0 -and $b.Height -gt 0) {
                $script:Settings.Window = '{0},{1},{2},{3},{4}' -f [int]$b.Left, [int]$b.Top, [int]$b.Width, [int]$b.Height, $(if ($window.WindowState -eq 'Maximized') { 1 } else { 0 })
            }
            $script:Settings.LastTab = "$($ui.Tabs.SelectedIndex)"
            $script:Settings.SizeVersion = '2'
            Save-AppSetting
        })
    $window.Add_ContentRendered({
            foreach ($p in 'Ws', 'Db', 'An') { Invoke-Safely { Show-Pages $p } }
            Set-Status 'Pick a tab, make a puzzle, then print it or save it to Word. F1 for help.'
            if ($env:PZM_TEST_HOOK) { Invoke-Safely { . $env:PZM_TEST_HOOK } }
        })
    Write-AppLog "Started v$script:AppVersion from $script:ProgramDir"
    [void]$window.ShowDialog()
} catch {
    $inner = $_.Exception.InnerException
    $where = if ($inner -and $inner.ErrorRecord) { $inner.ErrorRecord.InvocationInfo.PositionMessage + ' ' + $inner.ErrorRecord.ScriptStackTrace } else { $_.InvocationInfo.PositionMessage }
    Write-AppLog "Error: $($_.Exception.Message) $where"
    [void][Windows.MessageBox]::Show("$script:AppName couldn't start:`n`n$($_.Exception.Message)`n`nDetails are in $script:LogPath", $script:AppName, 'OK', 'Error')
    exit 1
}
