#Requires -Version 5.1
<#
.SYNOPSIS
  cleanup_logs.sh のテキストレポートを Excel ブックに変換します。

.DESCRIPTION
  Tera Term の SSH SCP などで Windows へコピーしたテキストを読み、
  ディレクトリ構造、ファイルサイズ、ディレクトリサイズ、ECSサービス別情報、
  削除対象、削除見込、経過日数、ディスク容量を Excel に出力します。

  本文フォントは Meiryo UI、文字色は #333333、見出しのアクセントは #1A2B4C、
  警告・注意は #800020 です。配色は白とグレーのモノトーンを基調にします。
  Windows PowerShell 5.1 と、インストール済みの Microsoft Excel が必要です。

.PARAMETER InputFile
  cleanup_logs.sh が出力したテキストファイル。

.PARAMETER OutputFile
  出力する xlsx。省略時は入力と同じ場所・同じ名前の .xlsx です。

.PARAMETER ParseOnly
  Excel を起動せず、読み取り結果の件数だけを表示します。

.PARAMETER PickFile
  互換オプション。設定・進捗ダイアログを開きます。

.PARAMETER ShowDialog
  設定・進捗ダイアログを開きます。Convert-CleanupReportToExcel.bat の起動で使います。

.PARAMETER TreeMaxDepth
  ディレクトリ構造シートに出力する最大深さ (0 以上の整数)。-1 または省略時は無制限です。

.PARAMETER TreeDirsOnly
  ディレクトリ構造シートにディレクトリのみを出力します（ファイル・リンク行を除外）。

.PARAMETER SkipTreeSheet
  ディレクトリ構造シートの出力をスキップします。

.PARAMETER SkipDeleteTargetSheets
  削除対象ファイル・削除対象ディレクトリシートの出力をスキップします。

.PARAMETER SkipAnalytics
  詳細分析の集計をスキップします（分析シートも除外されます）。

.PARAMETER SkipPageSetup
  Excel の印刷設定（ページ設定）をスキップして処理を高速化します。

.PARAMETER SkipConditionalFormatting
  データテーブルの条件付き書式とオートフィルタをスキップして処理を高速化します。

.PARAMETER SkipSheets
  出力をスキップするシート名またはキー。配列とカンマ区切りに対応します（例: 'ディレクトリ構造,分析'）。

.EXAMPLE
  .\Convert-CleanupReportToExcel.bat

.EXAMPLE
  powershell.exe -NoProfile -Sta -ExecutionPolicy Bypass -File .\Convert-CleanupReportToExcel.ps1 -ShowDialog

.EXAMPLE
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Convert-CleanupReportToExcel.ps1 -InputFile .\delete_target_list.txt -TreeMaxDepth 4 -SkipPageSetup
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $false, Position = 0)]
    [string]$InputFile,

    [Parameter(Mandatory = $false)]
    [string]$OutputFile,

    [Parameter(Mandatory = $false)]
    [switch]$ParseOnly,

    [Parameter(Mandatory = $false)]
    [switch]$PickFile,

    [Parameter(Mandatory = $false)]
    [switch]$ShowDialog,

    [Parameter(Mandatory = $false)]
    [int]$TreeMaxDepth = -1,

    [Parameter(Mandatory = $false)]
    [switch]$TreeDirsOnly,

    [Parameter(Mandatory = $false)]
    [switch]$SkipTreeSheet,

    [Parameter(Mandatory = $false)]
    [switch]$SkipDeleteTargetSheets,

    [Parameter(Mandatory = $false)]
    [switch]$SkipAnalytics,

    [Parameter(Mandatory = $false)]
    [switch]$SkipPageSetup,

    [Parameter(Mandatory = $false)]
    [switch]$SkipConditionalFormatting,

    [Parameter(Mandatory = $false)]
    [string[]]$SkipSheets = @()
)

$script:ConverterRoot = $PSScriptRoot
$script:ConverterScriptPath = $PSCommandPath

function Get-OleColor {
    param(
        [int]$Red,
        [int]$Green,
        [int]$Blue
    )
    return ($Red + ($Green * 256) + ($Blue * 65536))
}

function Initialize-ReportPalette {
    $script:FontName = 'Meiryo UI'
    $script:ColorText = Get-OleColor 0x33 0x33 0x33
    $script:ColorAccent = Get-OleColor 0x1A 0x2B 0x4C
    $script:ColorWarn = Get-OleColor 0x80 0x00 0x20
    $script:ColorWhite = Get-OleColor 0xFF 0xFF 0xFF
    $script:ColorAlt = Get-OleColor 0xF7 0xF8 0xFA
    $script:ColorBand = Get-OleColor 0xE6 0xE8 0xEC
    $script:ColorLabel = Get-OleColor 0xF0 0xF1 0xF4
    $script:ColorLine = Get-OleColor 0xD5 0xD7 0xDC
    $script:ColorDir = Get-OleColor 0xEE 0xF0 0xF4
    $script:ColorTabMuted = Get-OleColor 0x5C 0x65 0x70
}

Initialize-ReportPalette

# ------------------------------------------------------------------------------
# 件数に比例する処理の高速化
# Windows PowerShell 5.1 では関数呼び出し 1 回に数十マイクロ秒かかり、[pscustomobject] は
# 1 件あたり約 1.8 KB を使う。構造行 (数十万〜百万行) の読み取りとシート行の作成は、
# C# の小さな補助クラスで行う。Add-Type が使えない環境では、同じ結果を返す
# PowerShell クラス (CleanupReportFastPs) に切り替える (遅いが結果は同じ)。
# C# のソースに日本語は入れない (表示文字列は PowerShell 側から渡す)。
# ------------------------------------------------------------------------------
$script:ReportFastSource = @'
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

public sealed class CleanupInventoryEntryV1
{
    public string Tier { get; set; }
    public string Service { get; set; }
    public string Kind { get; set; }
    public string Path { get; set; }
    public string LinkTarget { get; set; }
    public long OwnBytes { get; set; }
    public long AggBytes { get; set; }
    public string Mtime { get; set; }
    public int Depth { get; set; }
}

public sealed class CleanupAnalyticsScanResultV1
{
    public int[][] RootKindCounts { get; set; }
    public List<object> TopFileEntries { get; set; }
    public List<object> TopDirEntries { get; set; }
    public object OldestEntry { get; set; }
    public bool HasOldestWhen { get; set; }
    public DateTime OldestWhen { get; set; }
    public int[] AgeFileCount { get; set; }
    public long[] AgeBytes { get; set; }
    public int[] AgeDeleteCount { get; set; }
    public long[] AgeDeleteBytes { get; set; }
    public int CandidateCount { get; set; }
    public long CandidateBytes { get; set; }
    public int FreshCount { get; set; }
    public long FreshBytes { get; set; }
    public int ProtectedOldCount { get; set; }
    public long ProtectedOldBytes { get; set; }
    public int IntermediateLinkCount { get; set; }
    public long IntermediateLinkBytes { get; set; }
    public int OutsideCount { get; set; }
    public long OutsideBytes { get; set; }
    public int UnexplainedCount { get; set; }
    public long UnexplainedBytes { get; set; }
    public int UnknownCount { get; set; }
    public long UnknownBytes { get; set; }
    public int TotalFileLinkCount { get; set; }
}

public sealed class CleanupDeleteScanResultV1
{
    public HashSet<string> DeleteFileSet { get; set; }
    public HashSet<string> DeleteDirSet { get; set; }
    public int DeleteFileDuplicates { get; set; }
    public int DeleteDirDuplicates { get; set; }
    public Dictionary<string, long[]> ServiceStats { get; set; }
    public long ReclaimFileBytes { get; set; }
    public int ReclaimFileKnown { get; set; }
    public int ReclaimFileMissing { get; set; }
    public long ReclaimDirBytes { get; set; }
    public int ReclaimDirMissing { get; set; }
    public int[] SummaryDeleteCounts { get; set; }
    public List<string> ContradictionPaths { get; set; }
    public List<int> ContradictionTargetIndexes { get; set; }
    public long FreedBytes { get; set; }
    public bool FreedComplete { get; set; }
}

public sealed class CleanupPreviewScanResultV1
{
    public int TotalLines { get; set; }
    public int InventoryEntryCount { get; set; }
    public int InventoryDirCount { get; set; }
    public int ServiceCount { get; set; }
    public int SummaryServiceCount { get; set; }
    public int DeleteFileCount { get; set; }
    public int DeleteDirCount { get; set; }
    public int DeleteIssueCount { get; set; }
    public int CurrentLinkCount { get; set; }
    public int DiskLineCount { get; set; }
    public int MaxObservedDepth { get; set; }
    public string ReportMaxDepth { get; set; }
    public string ExecutedAt { get; set; }
    public string BaseDir { get; set; }
    public string ExecutionMode { get; set; }
    public Dictionary<int, int> DepthCountsAll { get; set; }
    public Dictionary<int, int> DepthCountsDirs { get; set; }
}

public static class CleanupReportFastV1
{
    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

    public static int GetWindowProcessId(long hWnd)
    {
        if (hWnd == 0) { return 0; }
        uint pid = 0;
        GetWindowThreadProcessId(new IntPtr(hWnd), out pid);
        return (int)pid;
    }

    // prefixes: [0]=ExecutedAt, [1]=BaseDir, [2]=ExecutionMode, [3]=SecCurrent, [4]=SecServices,
    //           [5]=SecDiskBefore, [6]=SecDiskAfter, [7]=SecFiles, [8]=SecDirs, [9]=SecDeleteIssues,
    //           [10]=TotalWord, [11]=CountUnit, [12]=NoneLiteral
    public static CleanupPreviewScanResultV1 ScanReportPreview(string path, string[] prefixes, System.Collections.IDictionary progressState)
    {
        CleanupPreviewScanResultV1 res = new CleanupPreviewScanResultV1();
        res.MaxObservedDepth = -1;
        res.ExecutedAt = string.Empty;
        res.BaseDir = string.Empty;
        res.ExecutionMode = string.Empty;
        Dictionary<int, int> depthAll = new Dictionary<int, int>();
        Dictionary<int, int> depthDirs = new Dictionary<int, int>();
        res.DepthCountsAll = depthAll;
        res.DepthCountsDirs = depthDirs;

        Regex svcRowRx = new Regex(@"\s{2,}\d+\s+" + Regex.Escape(prefixes[11]) + @"\s+\d+\s+" + Regex.Escape(prefixes[11]), RegexOptions.CultureInvariant);
        Regex eqRx = new Regex(@"^=+$", RegexOptions.CultureInvariant);

        int section = 0; // 0=preamble, 1=current, 2=services, 3=disk, 4=files, 5=dirs, 6=deleteissues, 99=other
        bool inInv = false;
        UTF8Encoding utf8 = new UTF8Encoding(false);
        using (StreamReader reader = new StreamReader(path, utf8, true, 65536))
        {
            string line;
            while ((line = reader.ReadLine()) != null)
            {
                res.TotalLines++;
                if ((res.TotalLines % 5000) == 0 && progressState != null && progressState.Contains("CancelRequested"))
                {
                    object cancelObj = progressState["CancelRequested"];
                    if (cancelObj is bool && (bool)cancelObj)
                    {
                        throw new OperationCanceledException();
                    }
                }
                if (res.TotalLines == 1 && line.Length > 0 && line[0] == '\uFEFF')
                {
                    line = line.Substring(1);
                }
                if (line == "INVENTORY_TSV_BEGIN") { inInv = true; continue; }
                if (line == "INVENTORY_TSV_END") { inInv = false; continue; }
                if (inInv)
                {
                    if (line.Length < 2 || line[0] == '#') { continue; }
                    if (line[0] == 'E' && line[1] == '\t')
                    {
                        int lastTab = line.LastIndexOf('\t');
                        if (lastTab > 0)
                        {
                            int depthVal;
                            if (int.TryParse(line.Substring(lastTab + 1), NumberStyles.Integer, CultureInfo.InvariantCulture, out depthVal))
                            {
                                // Ensure at least 9 tabs (10 fields) and locate 4th field (Kind)
                                int t1 = line.IndexOf('\t', 2);
                                int t2 = t1 >= 0 ? line.IndexOf('\t', t1 + 1) : -1;
                                int t3 = t2 >= 0 ? line.IndexOf('\t', t2 + 1) : -1;
                                if (t3 > t2 && t3 < lastTab)
                                {
                                    res.InventoryEntryCount++;
                                    if (depthVal > res.MaxObservedDepth) { res.MaxObservedDepth = depthVal; }
                                    int cAll;
                                    depthAll[depthVal] = depthAll.TryGetValue(depthVal, out cAll) ? (cAll + 1) : 1;
                                    if (t3 - t2 == 2 && line[t2 + 1] == 'D')
                                    {
                                        res.InventoryDirCount++;
                                        int cDir;
                                        depthDirs[depthVal] = depthDirs.TryGetValue(depthVal, out cDir) ? (cDir + 1) : 1;
                                    }
                                }
                            }
                        }
                    }
                    else if (line[0] == 'S' && line[1] == '\t')
                    {
                        res.ServiceCount++;
                    }
                    else if (line.StartsWith("H\tmax_depth\t", StringComparison.Ordinal))
                    {
                        string val = line.Substring(12).Trim();
                        if (!string.IsNullOrEmpty(val) && val != "unlimited")
                        {
                            res.ReportMaxDepth = val;
                        }
                    }
                    continue;
                }
                if (line.Length > 2 && line[0] == '[')
                {
                    string trimmed = line.Trim();
                    if (trimmed.Length > 2 && trimmed[trimmed.Length - 1] == ']')
                    {
                        string title = trimmed.Substring(1, trimmed.Length - 2);
                        if (title.StartsWith(prefixes[3], StringComparison.Ordinal)) { section = 1; }
                        else if (title.StartsWith(prefixes[4], StringComparison.Ordinal)) { section = 2; }
                        else if (title == prefixes[5] || title == prefixes[6]) { section = 3; }
                        else if (title.StartsWith(prefixes[7], StringComparison.Ordinal)) { section = 4; }
                        else if (title.StartsWith(prefixes[8], StringComparison.Ordinal)) { section = 5; }
                        else if (title == prefixes[9]) { section = 6; }
                        else { section = 99; }
                        continue;
                    }
                }
                switch (section)
                {
                    case 0:
                    {
                        int colon = line.IndexOf(':');
                        if (colon > 0)
                        {
                            string lbl = line.Substring(0, colon).Trim();
                            string val = line.Substring(colon + 1).Trim();
                            if (lbl == prefixes[0]) { res.ExecutedAt = val; }
                            else if (lbl == prefixes[1]) { res.BaseDir = val; }
                            else if (lbl == prefixes[2]) { res.ExecutionMode = val; }
                        }
                        break;
                    }
                    case 1:
                        if (line.IndexOf("->", StringComparison.Ordinal) >= 0) { res.CurrentLinkCount++; }
                        break;
                    case 2:
                        if (svcRowRx.IsMatch(line) && !line.TrimStart().StartsWith(prefixes[10], StringComparison.Ordinal))
                        {
                            res.SummaryServiceCount++;
                        }
                        break;
                    case 3:
                        if (!string.IsNullOrWhiteSpace(line)) { res.DiskLineCount++; }
                        break;
                    case 4:
                    {
                        string t = line.TrimEnd('\r');
                        if (t.Length > 0 && t != prefixes[12] && !eqRx.IsMatch(t)) { res.DeleteFileCount++; }
                        break;
                    }
                    case 5:
                    {
                        string t = line.TrimEnd('\r');
                        if (t.Length > 0 && t != prefixes[12] && !eqRx.IsMatch(t)) { res.DeleteDirCount++; }
                        break;
                    }
                    case 6:
                    {
                        string t = line.Trim();
                        if (t.Length > 0 && t != prefixes[12] && !eqRx.IsMatch(t)) { res.DeleteIssueCount++; }
                        break;
                    }
                }
            }
        }
        return res;
    }
    private static readonly string[] Units = new string[] { "B", "KB", "MB", "GB", "TB", "PB" };
    private static readonly Regex ServicePattern = new Regex("/(front|back)/logs/([^/]+)(/|$)", RegexOptions.CultureInvariant);
    private static readonly Regex DatePattern = new Regex(@"(\d{4})-(\d{2})-(\d{2})", RegexOptions.CultureInvariant);

    private sealed class DateCacheEntry
    {
        public bool HasWhen;
        public DateTime When;
        public bool HasDays;
        public int Days;
        public int Bucket;
    }

    private sealed class TopItem
    {
        public long Bytes;
        public string Path;
        public CleanupInventoryEntryV1 Entry;
    }

    public static Dictionary<string, object> BuildInventoryIndex(List<object> entries)
    {
        int cap = entries != null ? entries.Count : 0;
        Dictionary<string, object> index = new Dictionary<string, object>(cap, StringComparer.Ordinal);
        if (entries == null) { return index; }
        for (int i = 0; i < entries.Count; i++)
        {
            object item = entries[i];
            if (item == null) { continue; }
            CleanupInventoryEntryV1 e = item as CleanupInventoryEntryV1;
            if (e == null) { return null; }
            if (e.Path != null)
            {
                index[e.Path] = e;
            }
        }
        return index;
    }

    public static CleanupDeleteScanResultV1 ScanDeleteTargetsForAnalytics(
        List<string> deleteFiles,
        List<string> deleteDirs,
        Dictionary<string, object> index,
        string[] summaryRoots,
        string[] summaryPrefixes,
        string[] targetTrim,
        string[] targetPrefixes,
        bool canAttribute,
        HashSet<string> blocked)
    {
        CleanupDeleteScanResultV1 res = new CleanupDeleteScanResultV1();
        int fileCap = deleteFiles != null ? deleteFiles.Count : 0;
        int dirCap = deleteDirs != null ? deleteDirs.Count : 0;
        HashSet<string> deleteFileSet = new HashSet<string>(StringComparer.Ordinal);
        HashSet<string> deleteDirSet = new HashSet<string>(StringComparer.Ordinal);
        Dictionary<string, long[]> serviceStats = new Dictionary<string, long[]>(StringComparer.Ordinal);
        int sumCount = summaryRoots != null ? summaryRoots.Length : 0;
        int[] summaryDeleteCounts = new int[sumCount];
        int targetCount = targetTrim != null ? targetTrim.Length : 0;
        List<string> contradictionPaths = new List<string>();
        List<int> contradictionTargetIndexes = new List<int>();

        int fileDups = 0;
        long reclaimFileBytes = 0;
        int reclaimFileKnown = 0;
        int reclaimFileMissing = 0;
        long freedBytes = 0;
        bool freedComplete = canAttribute;

        if (deleteFiles != null)
        {
            for (int i = 0; i < fileCap; i++)
            {
                string path = deleteFiles[i] ?? string.Empty;
                if (!deleteFileSet.Add(path)) { fileDups++; }
                object foundObj = null;
                CleanupInventoryEntryV1 entry = null;
                if (index != null && index.TryGetValue(path, out foundObj))
                {
                    entry = foundObj as CleanupInventoryEntryV1;
                }
                string key = "-";
                if (entry != null && !string.IsNullOrEmpty(entry.Tier) && !string.IsNullOrEmpty(entry.Service) && entry.Tier != "-" && entry.Service != "-")
                {
                    key = entry.Tier + "/" + entry.Service;
                }
                else
                {
                    Match m = ServicePattern.Match(path);
                    if (m.Success) { key = m.Groups[1].Value + "/" + m.Groups[2].Value; }
                }
                long[] stat;
                if (!serviceStats.TryGetValue(key, out stat))
                {
                    stat = new long[6];
                    serviceStats[key] = stat;
                }
                stat[1]++;
                if (entry != null)
                {
                    long own = entry.OwnBytes;
                    reclaimFileBytes += own;
                    reclaimFileKnown++;
                    stat[0] += own;
                }
                else
                {
                    reclaimFileMissing++;
                    stat[2]++;
                }
                if (sumCount > 0)
                {
                    for (int si = 0; si < sumCount; si++)
                    {
                        if (path.StartsWith(summaryPrefixes[si], StringComparison.Ordinal) || string.Equals(path, summaryRoots[si], StringComparison.Ordinal))
                        {
                            summaryDeleteCounts[si]++;
                            break;
                        }
                    }
                }
                if (targetCount > 0)
                {
                    for (int ti = 0; ti < targetCount; ti++)
                    {
                        if (path.StartsWith(targetPrefixes[ti], StringComparison.Ordinal) || string.Equals(path, targetTrim[ti], StringComparison.Ordinal))
                        {
                            contradictionPaths.Add(path);
                            contradictionTargetIndexes.Add(ti);
                            break;
                        }
                    }
                }
                if (canAttribute && (blocked == null || !blocked.Contains(path)))
                {
                    if (entry != null) { freedBytes += entry.OwnBytes; }
                    else { freedComplete = false; }
                }
            }
        }

        int dirDups = 0;
        long reclaimDirBytes = 0;
        int reclaimDirMissing = 0;
        if (deleteDirs != null)
        {
            for (int i = 0; i < dirCap; i++)
            {
                string path = deleteDirs[i] ?? string.Empty;
                if (!deleteDirSet.Add(path)) { dirDups++; }
                object foundObj = null;
                CleanupInventoryEntryV1 entry = null;
                if (index != null && index.TryGetValue(path, out foundObj))
                {
                    entry = foundObj as CleanupInventoryEntryV1;
                }
                string key = "-";
                if (entry != null && !string.IsNullOrEmpty(entry.Tier) && !string.IsNullOrEmpty(entry.Service) && entry.Tier != "-" && entry.Service != "-")
                {
                    key = entry.Tier + "/" + entry.Service;
                }
                else
                {
                    Match m = ServicePattern.Match(path);
                    if (m.Success) { key = m.Groups[1].Value + "/" + m.Groups[2].Value; }
                }
                long[] stat;
                if (!serviceStats.TryGetValue(key, out stat))
                {
                    stat = new long[6];
                    serviceStats[key] = stat;
                }
                stat[4]++;
                if (entry != null)
                {
                    long own = entry.OwnBytes;
                    reclaimDirBytes += own;
                    stat[3] += own;
                }
                else
                {
                    reclaimDirMissing++;
                    stat[5]++;
                }
                if (targetCount > 0)
                {
                    for (int ti = 0; ti < targetCount; ti++)
                    {
                        if (path.StartsWith(targetPrefixes[ti], StringComparison.Ordinal) || string.Equals(path, targetTrim[ti], StringComparison.Ordinal))
                        {
                            contradictionPaths.Add(path);
                            contradictionTargetIndexes.Add(ti);
                            break;
                        }
                    }
                }
            }
        }

        res.DeleteFileSet = deleteFileSet;
        res.DeleteDirSet = deleteDirSet;
        res.DeleteFileDuplicates = fileDups;
        res.DeleteDirDuplicates = dirDups;
        res.ServiceStats = serviceStats;
        res.ReclaimFileBytes = reclaimFileBytes;
        res.ReclaimFileKnown = reclaimFileKnown;
        res.ReclaimFileMissing = reclaimFileMissing;
        res.ReclaimDirBytes = reclaimDirBytes;
        res.ReclaimDirMissing = reclaimDirMissing;
        res.SummaryDeleteCounts = summaryDeleteCounts;
        res.ContradictionPaths = contradictionPaths;
        res.ContradictionTargetIndexes = contradictionTargetIndexes;
        res.FreedBytes = freedBytes;
        res.FreedComplete = freedComplete;
        return res;
    }

    private static void InsertTop(List<TopItem> list, CleanupInventoryEntryV1 entry, long bytes, string path, int max)
    {
        int pos = list.Count;
        for (int i = 0; i < list.Count; i++)
        {
            TopItem other = list[i];
            if (bytes > other.Bytes || (bytes == other.Bytes && string.CompareOrdinal(path, other.Path) < 0))
            {
                pos = i;
                break;
            }
        }
        if (pos >= max) { return; }
        TopItem item = new TopItem();
        item.Bytes = bytes;
        item.Path = path;
        item.Entry = entry;
        list.Insert(pos, item);
        if (list.Count > max) { list.RemoveAt(list.Count - 1); }
    }

    private static DateCacheEntry ParseDateInfo(string dateKey, bool hasCutoff, DateTime cutoffDate)
    {
        DateCacheEntry info = new DateCacheEntry();
        info.HasWhen = false;
        info.HasDays = false;
        info.Bucket = 5;
        if (!string.IsNullOrEmpty(dateKey))
        {
            int y = 0, m = 0, d = 0;
            bool parsed = false;
            if (dateKey.Length == 10 && dateKey[4] == '-' && dateKey[7] == '-')
            {
                if (int.TryParse(dateKey.Substring(0, 4), NumberStyles.None, CultureInfo.InvariantCulture, out y) &&
                    int.TryParse(dateKey.Substring(5, 2), NumberStyles.None, CultureInfo.InvariantCulture, out m) &&
                    int.TryParse(dateKey.Substring(8, 2), NumberStyles.None, CultureInfo.InvariantCulture, out d))
                {
                    parsed = true;
                }
            }
            else
            {
                Match mm = DatePattern.Match(dateKey);
                if (mm.Success)
                {
                    y = int.Parse(mm.Groups[1].Value, CultureInfo.InvariantCulture);
                    m = int.Parse(mm.Groups[2].Value, CultureInfo.InvariantCulture);
                    d = int.Parse(mm.Groups[3].Value, CultureInfo.InvariantCulture);
                    parsed = true;
                }
            }
            if (parsed)
            {
                try
                {
                    DateTime dt = new DateTime(y, m, d);
                    info.HasWhen = true;
                    info.When = dt;
                    if (hasCutoff)
                    {
                        int days = (cutoffDate - dt).Days;
                        info.HasDays = true;
                        info.Days = days;
                        if (days <= 0) { info.Bucket = 0; }
                        else if (days <= 7) { info.Bucket = 1; }
                        else if (days <= 30) { info.Bucket = 2; }
                        else if (days <= 90) { info.Bucket = 3; }
                        else { info.Bucket = 4; }
                    }
                }
                catch { }
            }
        }
        return info;
    }

    public static CleanupAnalyticsScanResultV1 ScanInventoryForAnalytics(
        List<object> entries,
        HashSet<string> deleteFileSet,
        HashSet<string> linkPathSet,
        HashSet<string> intermediateLinkSet,
        string[] targetTrim,
        string[] targetPrefixes,
        bool protectAll,
        string[] roots,
        string[] rootPrefixes,
        bool hasCutoff,
        DateTime cutoffDate,
        bool computeRetention)
    {
        CleanupAnalyticsScanResultV1 res = new CleanupAnalyticsScanResultV1();
        int rootCount = roots != null ? roots.Length : 0;
        int[][] rootKindCounts = new int[rootCount][];
        for (int i = 0; i < rootCount; i++) { rootKindCounts[i] = new int[4]; }
        int targetCount = targetTrim != null ? targetTrim.Length : 0;

        List<TopItem> topFiles = new List<TopItem>(21);
        List<TopItem> topDirs = new List<TopItem>(21);
        long topFileMin = -1;
        string topFileMinPath = string.Empty;
        long topDirMin = -1;
        string topDirMinPath = string.Empty;

        CleanupInventoryEntryV1 oldestEntry = null;
        string oldestKey = string.Empty;
        DateTime oldestWhen = DateTime.MinValue;
        bool hasOldestWhen = false;

        int[] ageFileCount = new int[6];
        long[] ageBytes = new long[6];
        int[] ageDeleteCount = new int[6];
        long[] ageDeleteBytes = new long[6];

        int candidateCount = 0; long candidateBytes = 0;
        int freshCount = 0; long freshBytes = 0;
        int protectedOldCount = 0; long protectedOldBytes = 0;
        int intermediateLinkCount = 0; long intermediateLinkBytes = 0;
        int outsideCount = 0; long outsideBytes = 0;
        int unexplainedCount = 0; long unexplainedBytes = 0;
        int unknownCount = 0; long unknownBytes = 0;
        int totalFileLinkCount = 0;

        Dictionary<string, DateCacheEntry> dateCache = new Dictionary<string, DateCacheEntry>(StringComparer.Ordinal);
        DateTime cutoff = cutoffDate.Date;

        if (entries != null)
        {
            for (int i = 0; i < entries.Count; i++)
            {
                CleanupInventoryEntryV1 entry = entries[i] as CleanupInventoryEntryV1;
                if (entry == null) { continue; }
                string kind = entry.Kind ?? string.Empty;
                string path = entry.Path ?? string.Empty;

                int rootIndex = -1;
                for (int ri = 0; ri < rootCount; ri++)
                {
                    if (path.StartsWith(rootPrefixes[ri], StringComparison.Ordinal) || string.Equals(path, roots[ri], StringComparison.Ordinal))
                    {
                        rootIndex = ri;
                        break;
                    }
                }
                if (rootIndex >= 0)
                {
                    int[] kc = rootKindCounts[rootIndex];
                    if (kind == "F") { kc[0]++; }
                    else if (kind == "D") { kc[1]++; }
                    else if (kind == "L") { kc[2]++; }
                    else { kc[3]++; }
                }

                if (kind == "D")
                {
                    if (entry.Depth > 0)
                    {
                        long agg = entry.AggBytes;
                        if (topDirs.Count < 20 || agg > topDirMin || (agg == topDirMin && string.CompareOrdinal(path, topDirMinPath) < 0))
                        {
                            InsertTop(topDirs, entry, agg, path, 20);
                            if (topDirs.Count >= 20)
                            {
                                topDirMin = topDirs[19].Bytes;
                                topDirMinPath = topDirs[19].Path;
                            }
                        }
                    }
                    continue;
                }

                bool isFile = (kind == "F");
                if (!isFile && kind != "L") { continue; }

                totalFileLinkCount++;
                long own = entry.OwnBytes;
                string mtime = entry.Mtime ?? string.Empty;
                string dateKey = mtime;
                if (mtime.Length >= 10 && mtime[4] == '-' && mtime[7] == '-')
                {
                    dateKey = mtime.Substring(0, 10);
                }
                DateCacheEntry info;
                if (!dateCache.TryGetValue(dateKey, out info))
                {
                    info = ParseDateInfo(dateKey, hasCutoff, cutoff);
                    dateCache[dateKey] = info;
                }

                if (isFile)
                {
                    if (topFiles.Count < 20 || own > topFileMin || (own == topFileMin && string.CompareOrdinal(path, topFileMinPath) < 0))
                    {
                        InsertTop(topFiles, entry, own, path, 20);
                        if (topFiles.Count >= 20)
                        {
                            topFileMin = topFiles[19].Bytes;
                            topFileMinPath = topFiles[19].Path;
                        }
                    }
                    if (info.HasWhen)
                    {
                        int cmp = 1;
                        if (oldestEntry != null)
                        {
                            cmp = string.CompareOrdinal(mtime, oldestKey);
                            if (cmp == 0) { cmp = string.CompareOrdinal(oldestEntry.Path, path); }
                            else { cmp = -cmp; }
                        }
                        if (oldestEntry == null || cmp > 0)
                        {
                            oldestEntry = entry;
                            oldestKey = mtime;
                            oldestWhen = info.When;
                            hasOldestWhen = true;
                        }
                    }
                }

                int b = info.Bucket;
                ageFileCount[b]++;
                ageBytes[b] += own;
                bool inDelete = (deleteFileSet != null && deleteFileSet.Contains(path));
                if (inDelete)
                {
                    ageDeleteCount[b]++;
                    ageDeleteBytes[b] += own;
                }

                if (!computeRetention) { continue; }

                if (inDelete)
                {
                    candidateCount++;
                    candidateBytes += own;
                    continue;
                }

                bool underProtected = protectAll || (linkPathSet != null && linkPathSet.Contains(path));
                if (!underProtected && targetCount > 0)
                {
                    for (int ti = 0; ti < targetCount; ti++)
                    {
                        if (path.StartsWith(targetPrefixes[ti], StringComparison.Ordinal) || string.Equals(path, targetTrim[ti], StringComparison.Ordinal))
                        {
                            underProtected = true;
                            break;
                        }
                    }
                }
                if (underProtected)
                {
                    if (!info.HasDays) { unknownCount++; unknownBytes += own; }
                    else if (info.Days <= 0) { freshCount++; freshBytes += own; }
                    else { protectedOldCount++; protectedOldBytes += own; }
                    continue;
                }

                bool isIntermediate = (intermediateLinkSet != null && intermediateLinkSet.Contains(path));
                if (isIntermediate)
                {
                    if (!info.HasDays) { unknownCount++; unknownBytes += own; }
                    else if (info.Days <= 0) { freshCount++; freshBytes += own; }
                    else { intermediateLinkCount++; intermediateLinkBytes += own; }
                    continue;
                }

                if (rootIndex < 0)
                {
                    outsideCount++;
                    outsideBytes += own;
                    continue;
                }

                if (!info.HasDays) { unknownCount++; unknownBytes += own; }
                else if (info.Days <= 0) { freshCount++; freshBytes += own; }
                else { unexplainedCount++; unexplainedBytes += own; }
            }
        }

        List<object> topFileOut = new List<object>(topFiles.Count);
        for (int i = 0; i < topFiles.Count; i++) { topFileOut.Add(topFiles[i].Entry); }
        List<object> topDirOut = new List<object>(topDirs.Count);
        for (int i = 0; i < topDirs.Count; i++) { topDirOut.Add(topDirs[i].Entry); }

        res.RootKindCounts = rootKindCounts;
        res.TopFileEntries = topFileOut;
        res.TopDirEntries = topDirOut;
        res.OldestEntry = oldestEntry;
        res.HasOldestWhen = hasOldestWhen;
        res.OldestWhen = oldestWhen;
        res.AgeFileCount = ageFileCount;
        res.AgeBytes = ageBytes;
        res.AgeDeleteCount = ageDeleteCount;
        res.AgeDeleteBytes = ageDeleteBytes;
        res.CandidateCount = candidateCount;
        res.CandidateBytes = candidateBytes;
        res.FreshCount = freshCount;
        res.FreshBytes = freshBytes;
        res.ProtectedOldCount = protectedOldCount;
        res.ProtectedOldBytes = protectedOldBytes;
        res.IntermediateLinkCount = intermediateLinkCount;
        res.IntermediateLinkBytes = intermediateLinkBytes;
        res.OutsideCount = outsideCount;
        res.OutsideBytes = outsideBytes;
        res.UnexplainedCount = unexplainedCount;
        res.UnexplainedBytes = unexplainedBytes;
        res.UnknownCount = unknownCount;
        res.UnknownBytes = unknownBytes;
        res.TotalFileLinkCount = totalFileLinkCount;
        return res;
    }

    // 0: OK, 1: too few columns, 2: number parse error
    public static int AddEntryLine(string line, List<object> target)
    {
        if (line == null || target == null) { return 1; }
        string[] f = line.Split('\t');
        if (f.Length < 10) { return 1; }
        long own;
        long agg;
        int depth;
        if (!long.TryParse(f[6], NumberStyles.Integer, CultureInfo.InvariantCulture, out own) ||
            !long.TryParse(f[7], NumberStyles.Integer, CultureInfo.InvariantCulture, out agg) ||
            !int.TryParse(f[9], NumberStyles.Integer, CultureInfo.InvariantCulture, out depth) ||
            own < 0 || agg < 0 || depth < 0 || depth > f[4].Length)
        {
            return 2;
        }
        CleanupInventoryEntryV1 e = new CleanupInventoryEntryV1();
        e.Tier = UnescapeTsv(f[1]);
        e.Service = UnescapeTsv(f[2]);
        e.Kind = UnescapeTsv(f[3]);
        e.Path = UnescapeTsv(f[4]);
        e.LinkTarget = UnescapeTsv(f[5]);
        e.OwnBytes = own;
        e.AggBytes = agg;
        e.Mtime = UnescapeTsv(f[8]);
        e.Depth = depth;
        target.Add(e);
        return 0;
    }

    public static string UnescapeTsv(string value)
    {
        if (string.IsNullOrEmpty(value)) { return string.Empty; }
        if (value.IndexOf('\\') < 0) { return value; }
        StringBuilder sb = new StringBuilder(value.Length);
        for (int i = 0; i < value.Length; i++)
        {
            char ch = value[i];
            if (ch == '\\' && i + 1 < value.Length)
            {
                char next = value[i + 1];
                switch (next)
                {
                    case '\\': sb.Append('\\'); break;
                    case 't': sb.Append('\t'); break;
                    case 'n': sb.Append('\n'); break;
                    case 'r': sb.Append('\r'); break;
                    default: sb.Append('\\'); sb.Append(next); break;
                }
                i++;
            }
            else
            {
                sb.Append(ch);
            }
        }
        return sb.ToString();
    }

    // cleanup_logs.sh の human_bytes と同じ丸め (表示単位で 1 回だけ四捨五入)
    public static string FormatByteSize(long n)
    {
        if (n < 0) { return string.Empty; }
        if (n < 1024) { return n.ToString(CultureInfo.InvariantCulture) + " B"; }
        int i = 1;
        long d = 1024;
        while (i < 5 && n / d >= 1024) { d *= 1024; i++; }
        long tenths = (n / d) * 10 + ((n % d) * 10 + d / 2) / d;
        if (tenths >= 10240 && i < 5)
        {
            d *= 1024;
            i++;
            tenths = (n / d) * 10 + ((n % d) * 10 + d / 2) / d;
        }
        return (tenths / 10).ToString(CultureInfo.InvariantCulture) + "." + (tenths % 10).ToString(CultureInfo.InvariantCulture) + " " + Units[i];
    }

    public static string ToExcelText(string text)
    {
        if (string.IsNullOrEmpty(text)) { return string.Empty; }
        if (text.Length > 32767)
        {
            text = text.Substring(0, 32750) + "... (truncated)";
        }
        char lead = text[0];
        if (lead == '=' || lead == '+' || lead == '-' || lead == '@' || lead == '\'')
        {
            if (text.Length >= 32767)
            {
                text = text.Substring(0, 32749) + "... (truncated)";
            }
            return "'" + text;
        }
        return text;
    }

    // "yyyy-MM-dd HH:mm:ss" -> Excel serial date (double). null when not parseable.
    public static object ToExcelDate(string text)
    {
        DateTime parsed;
        if (!string.IsNullOrEmpty(text) && DateTime.TryParseExact(text, "yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture, DateTimeStyles.None, out parsed))
        {
            return parsed.ToOADate();
        }
        return null;
    }

    public static string GetLeaf(string path)
    {
        if (string.IsNullOrEmpty(path)) { return string.Empty; }
        string trim = path.TrimEnd('/');
        if (trim.Length == 0) { return "/"; }
        int index = trim.LastIndexOf('/');
        return index < 0 ? trim : trim.Substring(index + 1);
    }

    public static string[] TierServiceFromPath(string path)
    {
        if (!string.IsNullOrEmpty(path))
        {
            Match m = ServicePattern.Match(path);
            if (m.Success) { return new string[] { m.Groups[1].Value, m.Groups[2].Value }; }
        }
        return new string[] { "-", "-" };
    }

    private static bool KeepTreeEntry(CleanupInventoryEntryV1 e, int maxDepth, bool dirsOnly)
    {
        if (e == null) { return false; }
        if (maxDepth >= 0 && e.Depth > maxDepth) { return false; }
        if (dirsOnly && e.Kind != "D") { return false; }
        return true;
    }

    public static int CountTreeRows(List<object> entries, int maxDepth, bool dirsOnly)
    {
        int count = 0;
        if (entries == null) { return 0; }
        for (int i = 0; i < entries.Count; i++)
        {
            if (KeepTreeEntry(entries[i] as CleanupInventoryEntryV1, maxDepth, dirsOnly)) { count++; }
        }
        return count;
    }

    // labels: 0 dir, 1 file, 2 symlink, 3 other, 4 outside of services
    public static int FillTreeChunk(List<object> entries, int start, int maxDepth, bool dirsOnly, object[,] chunk, string[] labels, out int next)
    {
        int capacity = chunk.GetLength(0);
        int r = 0;
        int i = start;
        for (; i < entries.Count && r < capacity; i++)
        {
            CleanupInventoryEntryV1 e = entries[i] as CleanupInventoryEntryV1;
            if (!KeepTreeEntry(e, maxDepth, dirsOnly)) { continue; }
            long size = e.Kind == "D" ? e.AggBytes : e.OwnBytes;
            string kindLabel = e.Kind == "D" ? labels[0] : (e.Kind == "F" ? labels[1] : (e.Kind == "L" ? labels[2] : labels[3]));
            string service = e.Service == "-" ? labels[4] : e.Service;
            string leaf = GetLeaf(e.Path);
            string tree = e.Depth > 0 ? new string(' ', e.Depth * 2) + leaf : leaf;
            chunk[r, 0] = (double)e.Depth;
            chunk[r, 1] = ToExcelText(kindLabel);
            chunk[r, 2] = ToExcelText(e.Tier);
            chunk[r, 3] = ToExcelText(service);
            chunk[r, 4] = ToExcelText(tree);
            chunk[r, 5] = ToExcelText(e.Path);
            chunk[r, 6] = (double)size;
            chunk[r, 7] = FormatByteSize(size);
            object date = ToExcelDate(e.Mtime);
            chunk[r, 8] = date != null ? date : (object)ToExcelText(e.Mtime);
            chunk[r, 9] = ToExcelText(e.LinkTarget);
            r++;
        }
        next = i;
        return r;
    }

    // labels: 0 outside of services, 1 size unknown note
    // totals: [0] own bytes of rows found in the index, [1] rows found, [2] rows not found
    // missingRows receives the 0-based row numbers (from the first data row) of rows not found
    public static int FillTargetChunk(List<string> paths, int start, Dictionary<string, object> index, bool directorySize, bool inventoryPresent,
        object[,] chunk, string[] labels, long[] totals, List<int> missingRows, out int next)
    {
        int capacity = chunk.GetLength(0);
        int r = 0;
        int i = start;
        for (; i < paths.Count && r < capacity; i++)
        {
            string path = paths[i];
            object found;
            CleanupInventoryEntryV1 e = null;
            if (path != null && index.TryGetValue(path, out found)) { e = found as CleanupInventoryEntryV1; }
            string tier = "-";
            string service = labels[0];
            string mtime = string.Empty;
            string note = string.Empty;
            object sizeCell = string.Empty;
            string sizeText = string.Empty;
            if (e != null)
            {
                tier = e.Tier;
                service = e.Service == "-" ? labels[0] : e.Service;
                mtime = e.Mtime;
                long bytes = (directorySize || e.Kind == "D") ? e.AggBytes : e.OwnBytes;
                sizeCell = (double)bytes;
                sizeText = FormatByteSize(bytes);
                totals[0] += e.OwnBytes;
                totals[1]++;
            }
            else
            {
                string[] ts = TierServiceFromPath(path);
                tier = ts[0];
                if (ts[1] != "-") { service = ts[1]; }
                if (inventoryPresent)
                {
                    note = labels[1];
                    missingRows.Add(i);
                }
                totals[2]++;
            }
            chunk[r, 0] = ToExcelText(path);
            chunk[r, 1] = ToExcelText(tier);
            chunk[r, 2] = ToExcelText(service);
            chunk[r, 3] = sizeCell;
            chunk[r, 4] = sizeText;
            object date = ToExcelDate(mtime);
            chunk[r, 5] = date != null ? date : (object)ToExcelText(mtime);
            chunk[r, 6] = ToExcelText(note);
            r++;
        }
        next = i;
        return r;
    }
}
'@

# Add-Type が使えない環境向け。CleanupReportFastV1 と同じ結果を返す。
class CleanupInventoryEntryPs {
    [string]$Tier
    [string]$Service
    [string]$Kind
    [string]$Path
    [string]$LinkTarget
    [long]$OwnBytes
    [long]$AggBytes
    [string]$Mtime
    [int]$Depth
}

class CleanupAnalyticsScanResultPs {
    [object[]]$RootKindCounts
    [System.Collections.Generic.List[object]]$TopFileEntries
    [System.Collections.Generic.List[object]]$TopDirEntries
    [object]$OldestEntry
    [bool]$HasOldestWhen
    [datetime]$OldestWhen
    [int[]]$AgeFileCount
    [long[]]$AgeBytes
    [int[]]$AgeDeleteCount
    [long[]]$AgeDeleteBytes
    [int]$CandidateCount
    [long]$CandidateBytes
    [int]$FreshCount
    [long]$FreshBytes
    [int]$ProtectedOldCount
    [long]$ProtectedOldBytes
    [int]$IntermediateLinkCount
    [long]$IntermediateLinkBytes
    [int]$OutsideCount
    [long]$OutsideBytes
    [int]$UnexplainedCount
    [long]$UnexplainedBytes
    [int]$UnknownCount
    [long]$UnknownBytes
    [int]$TotalFileLinkCount
}

class CleanupDeleteScanResultPs {
    [System.Collections.Generic.HashSet[string]]$DeleteFileSet
    [System.Collections.Generic.HashSet[string]]$DeleteDirSet
    [int]$DeleteFileDuplicates
    [int]$DeleteDirDuplicates
    [System.Collections.Generic.Dictionary[string, long[]]]$ServiceStats
    [long]$ReclaimFileBytes
    [int]$ReclaimFileKnown
    [int]$ReclaimFileMissing
    [long]$ReclaimDirBytes
    [int]$ReclaimDirMissing
    [int[]]$SummaryDeleteCounts
    [System.Collections.Generic.List[string]]$ContradictionPaths
    [System.Collections.Generic.List[int]]$ContradictionTargetIndexes
    [long]$FreedBytes
    [bool]$FreedComplete
}

class CleanupReportFastPs {
    static [System.Collections.Generic.Dictionary[string, object]] BuildInventoryIndex([System.Collections.Generic.List[object]]$entries) {
        $index = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal)
        if ($null -eq $entries) { return $index }
        foreach ($e in $entries) {
            if ($null -ne $e -and $null -ne $e.Path) {
                $index[[string]$e.Path] = $e
            }
        }
        return $index
    }

    static [object] ScanDeleteTargetsForAnalytics(
        [System.Collections.Generic.List[string]]$deleteFiles,
        [System.Collections.Generic.List[string]]$deleteDirs,
        [System.Collections.Generic.Dictionary[string, object]]$index,
        [string[]]$summaryRoots,
        [string[]]$summaryPrefixes,
        [string[]]$targetTrim,
        [string[]]$targetPrefixes,
        [bool]$canAttribute,
        [System.Collections.Generic.HashSet[string]]$blocked) {
        $res = [CleanupDeleteScanResultPs]::new()
        $ordinal = [System.StringComparison]::Ordinal
        $deleteFileSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
        $deleteDirSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
        $serviceStats = New-Object 'System.Collections.Generic.Dictionary[string,long[]]' ([System.StringComparer]::Ordinal)
        $sumCount = 0
        if ($null -ne $summaryRoots) { $sumCount = $summaryRoots.Length }
        $summaryDeleteCounts = New-Object 'int[]' $sumCount
        $targetCount = 0
        if ($null -ne $targetTrim) { $targetCount = $targetTrim.Length }
        $contradictionPaths = New-Object 'System.Collections.Generic.List[string]'
        $contradictionTargetIndexes = New-Object 'System.Collections.Generic.List[int]'
        $servicePattern = New-Object System.Text.RegularExpressions.Regex ('/(front|back)/logs/([^/]+)(/|$)', [System.Text.RegularExpressions.RegexOptions]::CultureInvariant)

        $fileDups = 0
        $reclaimFileBytes = [long]0
        $reclaimFileKnown = 0
        $reclaimFileMissing = 0
        $freedBytes = [long]0
        $freedComplete = $canAttribute

        if ($null -ne $deleteFiles) {
            foreach ($p in $deleteFiles) {
                $path = [string]$p
                if (-not $deleteFileSet.Add($path)) { $fileDups++ }
                $entry = $null
                $found = ($null -ne $index -and $index.TryGetValue($path, [ref]$entry))
                $key = '-'
                if ($found -and $null -ne $entry -and -not [string]::IsNullOrEmpty([string]$entry.Tier) -and -not [string]::IsNullOrEmpty([string]$entry.Service) -and [string]$entry.Tier -cne '-' -and [string]$entry.Service -cne '-') {
                    $key = [string]$entry.Tier + '/' + [string]$entry.Service
                }
                else {
                    $m = $servicePattern.Match($path)
                    if ($m.Success) { $key = $m.Groups[1].Value + '/' + $m.Groups[2].Value }
                }
                $stat = $null
                if (-not $serviceStats.TryGetValue($key, [ref]$stat)) {
                    $stat = New-Object 'long[]' 6
                    $serviceStats[$key] = $stat
                }
                $stat[1]++
                if ($found -and $null -ne $entry) {
                    $own = [long]$entry.OwnBytes
                    $reclaimFileBytes += $own
                    $reclaimFileKnown++
                    $stat[0] += $own
                }
                else {
                    $reclaimFileMissing++
                    $stat[2]++
                }
                for ($si = 0; $si -lt $sumCount; $si++) {
                    if ($path.StartsWith($summaryPrefixes[$si], $ordinal) -or $path -ceq $summaryRoots[$si]) {
                        $summaryDeleteCounts[$si]++
                        break
                    }
                }
                for ($ti = 0; $ti -lt $targetCount; $ti++) {
                    if ($path.StartsWith($targetPrefixes[$ti], $ordinal) -or $path -ceq $targetTrim[$ti]) {
                        [void]$contradictionPaths.Add($path)
                        [void]$contradictionTargetIndexes.Add($ti)
                        break
                    }
                }
                if ($canAttribute -and ($null -eq $blocked -or -not $blocked.Contains($path))) {
                    if ($found -and $null -ne $entry) { $freedBytes += [long]$entry.OwnBytes }
                    else { $freedComplete = $false }
                }
            }
        }

        $dirDups = 0
        $reclaimDirBytes = [long]0
        $reclaimDirMissing = 0
        if ($null -ne $deleteDirs) {
            foreach ($p in $deleteDirs) {
                $path = [string]$p
                if (-not $deleteDirSet.Add($path)) { $dirDups++ }
                $entry = $null
                $found = ($null -ne $index -and $index.TryGetValue($path, [ref]$entry))
                $key = '-'
                if ($found -and $null -ne $entry -and -not [string]::IsNullOrEmpty([string]$entry.Tier) -and -not [string]::IsNullOrEmpty([string]$entry.Service) -and [string]$entry.Tier -cne '-' -and [string]$entry.Service -cne '-') {
                    $key = [string]$entry.Tier + '/' + [string]$entry.Service
                }
                else {
                    $m = $servicePattern.Match($path)
                    if ($m.Success) { $key = $m.Groups[1].Value + '/' + $m.Groups[2].Value }
                }
                $stat = $null
                if (-not $serviceStats.TryGetValue($key, [ref]$stat)) {
                    $stat = New-Object 'long[]' 6
                    $serviceStats[$key] = $stat
                }
                $stat[4]++
                if ($found -and $null -ne $entry) {
                    $own = [long]$entry.OwnBytes
                    $reclaimDirBytes += $own
                    $stat[3] += $own
                }
                else {
                    $reclaimDirMissing++
                    $stat[5]++
                }
                for ($ti = 0; $ti -lt $targetCount; $ti++) {
                    if ($path.StartsWith($targetPrefixes[$ti], $ordinal) -or $path -ceq $targetTrim[$ti]) {
                        [void]$contradictionPaths.Add($path)
                        [void]$contradictionTargetIndexes.Add($ti)
                        break
                    }
                }
            }
        }

        $res.DeleteFileSet = $deleteFileSet
        $res.DeleteDirSet = $deleteDirSet
        $res.DeleteFileDuplicates = $fileDups
        $res.DeleteDirDuplicates = $dirDups
        $res.ServiceStats = $serviceStats
        $res.ReclaimFileBytes = $reclaimFileBytes
        $res.ReclaimFileKnown = $reclaimFileKnown
        $res.ReclaimFileMissing = $reclaimFileMissing
        $res.ReclaimDirBytes = $reclaimDirBytes
        $res.ReclaimDirMissing = $reclaimDirMissing
        $res.SummaryDeleteCounts = $summaryDeleteCounts
        $res.ContradictionPaths = $contradictionPaths
        $res.ContradictionTargetIndexes = $contradictionTargetIndexes
        $res.FreedBytes = $freedBytes
        $res.FreedComplete = $freedComplete
        return $res
    }

    static [void] InsertTopPs([System.Collections.Generic.List[object]]$list, [object]$entry, [long]$bytes, [string]$path, [int]$max) {
        $pos = $list.Count
        for ($i = 0; $i -lt $list.Count; $i++) {
            $other = $list[$i]
            if ($bytes -gt [long]$other.Bytes -or ($bytes -eq [long]$other.Bytes -and [string]::CompareOrdinal($path, [string]$other.Path) -lt 0)) {
                $pos = $i
                break
            }
        }
        if ($pos -ge $max) { return }
        $list.Insert($pos, [pscustomobject]@{ Bytes = $bytes; Path = $path; Entry = $entry })
        if ($list.Count -gt $max) { $list.RemoveAt($list.Count - 1) }
    }

    static [object] ScanInventoryForAnalytics(
        [System.Collections.Generic.List[object]]$entries,
        [System.Collections.Generic.HashSet[string]]$deleteFileSet,
        [System.Collections.Generic.HashSet[string]]$linkPathSet,
        [System.Collections.Generic.HashSet[string]]$intermediateLinkSet,
        [string[]]$targetTrim,
        [string[]]$targetPrefixes,
        [bool]$protectAll,
        [string[]]$roots,
        [string[]]$rootPrefixes,
        [bool]$hasCutoff,
        [datetime]$cutoffDate,
        [bool]$computeRetention) {
        $res = [CleanupAnalyticsScanResultPs]::new()
        $rootCount = 0
        if ($null -ne $roots) { $rootCount = $roots.Length }
        $rootKindCounts = New-Object 'object[]' $rootCount
        for ($i = 0; $i -lt $rootCount; $i++) { $rootKindCounts[$i] = New-Object 'int[]' 4 }
        $targetCount = 0
        if ($null -ne $targetTrim) { $targetCount = $targetTrim.Length }

        $topFiles = New-Object System.Collections.Generic.List[object]
        $topDirs = New-Object System.Collections.Generic.List[object]
        $topFileMin = [long]-1
        $topFileMinPath = ''
        $topDirMin = [long]-1
        $topDirMinPath = ''

        $oldestEntry = $null
        $oldestKey = ''
        $oldestWhen = [datetime]::MinValue
        $hasOldestWhen = $false

        $ageFileCount = New-Object 'int[]' 6
        $ageBytes = New-Object 'long[]' 6
        $ageDeleteCount = New-Object 'int[]' 6
        $ageDeleteBytes = New-Object 'long[]' 6

        $candidateCount = 0; $candidateBytes = [long]0
        $freshCount = 0; $freshBytes = [long]0
        $protectedOldCount = 0; $protectedOldBytes = [long]0
        $intermediateLinkCount = 0; $intermediateLinkBytes = [long]0
        $outsideCount = 0; $outsideBytes = [long]0
        $unexplainedCount = 0; $unexplainedBytes = [long]0
        $unknownCount = 0; $unknownBytes = [long]0
        $totalFileLinkCount = 0

        $dateCache = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal)
        $cutoff = $cutoffDate.Date
        $ordinal = [System.StringComparison]::Ordinal

        if ($null -ne $entries) {
            foreach ($entry in $entries) {
                if ($null -eq $entry) { continue }
                $kind = [string]$entry.Kind
                $path = [string]$entry.Path

                $rootIndex = -1
                for ($ri = 0; $ri -lt $rootCount; $ri++) {
                    if ($path.StartsWith($rootPrefixes[$ri], $ordinal) -or $path -ceq $roots[$ri]) {
                        $rootIndex = $ri
                        break
                    }
                }
                if ($rootIndex -ge 0) {
                    $kc = $rootKindCounts[$rootIndex]
                    if ($kind -ceq 'F') { $kc[0]++ }
                    elseif ($kind -ceq 'D') { $kc[1]++ }
                    elseif ($kind -ceq 'L') { $kc[2]++ }
                    else { $kc[3]++ }
                }

                if ($kind -ceq 'D') {
                    if ([int]$entry.Depth -gt 0) {
                        $agg = [long]$entry.AggBytes
                        if ($topDirs.Count -lt 20 -or $agg -gt $topDirMin -or ($agg -eq $topDirMin -and [string]::CompareOrdinal($path, $topDirMinPath) -lt 0)) {
                            [CleanupReportFastPs]::InsertTopPs($topDirs, $entry, $agg, $path, 20)
                            if ($topDirs.Count -ge 20) {
                                $topDirMin = [long]$topDirs[19].Bytes
                                $topDirMinPath = [string]$topDirs[19].Path
                            }
                        }
                    }
                    continue
                }

                $isFile = ($kind -ceq 'F')
                if (-not $isFile -and $kind -cne 'L') { continue }

                $totalFileLinkCount++
                $own = [long]$entry.OwnBytes
                $mtime = [string]$entry.Mtime
                $dateKey = $mtime
                if ($mtime.Length -ge 10 -and $mtime[4] -eq '-' -and $mtime[7] -eq '-') {
                    $dateKey = $mtime.Substring(0, 10)
                }
                $info = $null
                if (-not $dateCache.TryGetValue($dateKey, [ref]$info)) {
                    $whenVal = $null
                    $daysVal = $null
                    $bucketVal = 5
                    $mm = [regex]::Match($dateKey, '(\d{4})-(\d{2})-(\d{2})')
                    if ($mm.Success) {
                        try {
                            $whenVal = New-Object datetime ([int]$mm.Groups[1].Value), ([int]$mm.Groups[2].Value), ([int]$mm.Groups[3].Value)
                            if ($hasCutoff) {
                                $daysVal = $cutoff.Subtract($whenVal.Date).Days
                                if ($daysVal -le 0) { $bucketVal = 0 }
                                elseif ($daysVal -le 7) { $bucketVal = 1 }
                                elseif ($daysVal -le 30) { $bucketVal = 2 }
                                elseif ($daysVal -le 90) { $bucketVal = 3 }
                                else { $bucketVal = 4 }
                            }
                        }
                        catch {
                            $whenVal = $null
                        }
                    }
                    $info = [pscustomobject]@{ When = $whenVal; Days = $daysVal; Bucket = $bucketVal }
                    $dateCache[$dateKey] = $info
                }

                if ($isFile) {
                    if ($topFiles.Count -lt 20 -or $own -gt $topFileMin -or ($own -eq $topFileMin -and [string]::CompareOrdinal($path, $topFileMinPath) -lt 0)) {
                        [CleanupReportFastPs]::InsertTopPs($topFiles, $entry, $own, $path, 20)
                        if ($topFiles.Count -ge 20) {
                            $topFileMin = [long]$topFiles[19].Bytes
                            $topFileMinPath = [string]$topFiles[19].Path
                        }
                    }
                    if ($null -ne $info.When) {
                        $cmp = 1
                        if ($null -ne $oldestEntry) {
                            $cmp = [string]::CompareOrdinal($mtime, $oldestKey)
                            if ($cmp -eq 0) { $cmp = [string]::CompareOrdinal([string]$oldestEntry.Path, $path) }
                            else { $cmp = -$cmp }
                        }
                        if ($null -eq $oldestEntry -or $cmp -gt 0) {
                            $oldestEntry = $entry
                            $oldestKey = $mtime
                            $oldestWhen = [datetime]$info.When
                            $hasOldestWhen = $true
                        }
                    }
                }

                $b = [int]$info.Bucket
                $ageFileCount[$b]++
                $ageBytes[$b] += $own
                $inDelete = ($null -ne $deleteFileSet -and $deleteFileSet.Contains($path))
                if ($inDelete) {
                    $ageDeleteCount[$b]++
                    $ageDeleteBytes[$b] += $own
                }

                if (-not $computeRetention) { continue }

                if ($inDelete) {
                    $candidateCount++
                    $candidateBytes += $own
                    continue
                }

                $underProtected = $protectAll -or ($null -ne $linkPathSet -and $linkPathSet.Contains($path))
                if (-not $underProtected -and $targetCount -gt 0) {
                    for ($ti = 0; $ti -lt $targetCount; $ti++) {
                        if ($path.StartsWith($targetPrefixes[$ti], $ordinal) -or $path -ceq $targetTrim[$ti]) {
                            $underProtected = $true
                            break
                        }
                    }
                }
                if ($underProtected) {
                    if ($null -eq $info.Days) { $unknownCount++; $unknownBytes += $own }
                    elseif ([int]$info.Days -le 0) { $freshCount++; $freshBytes += $own }
                    else { $protectedOldCount++; $protectedOldBytes += $own }
                    continue
                }

                $isIntermediate = ($null -ne $intermediateLinkSet -and $intermediateLinkSet.Contains($path))
                if ($isIntermediate) {
                    if ($null -eq $info.Days) { $unknownCount++; $unknownBytes += $own }
                    elseif ([int]$info.Days -le 0) { $freshCount++; $freshBytes += $own }
                    else { $intermediateLinkCount++; $intermediateLinkBytes += $own }
                    continue
                }

                if ($rootIndex -lt 0) {
                    $outsideCount++
                    $outsideBytes += $own
                    continue
                }

                if ($null -eq $info.Days) { $unknownCount++; $unknownBytes += $own }
                elseif ([int]$info.Days -le 0) { $freshCount++; $freshBytes += $own }
                else { $unexplainedCount++; $unexplainedBytes += $own }
            }
        }

        $topFileOut = New-Object System.Collections.Generic.List[object]
        foreach ($item in $topFiles) { [void]$topFileOut.Add($item.Entry) }
        $topDirOut = New-Object System.Collections.Generic.List[object]
        foreach ($item in $topDirs) { [void]$topDirOut.Add($item.Entry) }

        $res.RootKindCounts = $rootKindCounts
        $res.TopFileEntries = $topFileOut
        $res.TopDirEntries = $topDirOut
        $res.OldestEntry = $oldestEntry
        $res.HasOldestWhen = $hasOldestWhen
        $res.OldestWhen = $oldestWhen
        $res.AgeFileCount = $ageFileCount
        $res.AgeBytes = $ageBytes
        $res.AgeDeleteCount = $ageDeleteCount
        $res.AgeDeleteBytes = $ageDeleteBytes
        $res.CandidateCount = $candidateCount
        $res.CandidateBytes = $candidateBytes
        $res.FreshCount = $freshCount
        $res.FreshBytes = $freshBytes
        $res.ProtectedOldCount = $protectedOldCount
        $res.ProtectedOldBytes = $protectedOldBytes
        $res.IntermediateLinkCount = $intermediateLinkCount
        $res.IntermediateLinkBytes = $intermediateLinkBytes
        $res.OutsideCount = $outsideCount
        $res.OutsideBytes = $outsideBytes
        $res.UnexplainedCount = $unexplainedCount
        $res.UnexplainedBytes = $unexplainedBytes
        $res.UnknownCount = $unknownCount
        $res.UnknownBytes = $unknownBytes
        $res.TotalFileLinkCount = $totalFileLinkCount
        return $res
    }
    static [int] AddEntryLine([string]$line, [System.Collections.Generic.List[object]]$target) {
        if ($null -eq $line -or $null -eq $target) { return 1 }
        $f = $line.Split([char]9)
        if ($f.Length -lt 10) { return 1 }
        $own = [long]0
        $agg = [long]0
        $depth = 0
        $inv = [System.Globalization.CultureInfo]::InvariantCulture
        $style = [System.Globalization.NumberStyles]::Integer
        if (-not ([long]::TryParse($f[6], $style, $inv, [ref]$own) -and [long]::TryParse($f[7], $style, $inv, [ref]$agg) -and [int]::TryParse($f[9], $style, $inv, [ref]$depth)) -or
            $own -lt 0 -or $agg -lt 0 -or $depth -lt 0 -or $depth -gt $f[4].Length) {
            return 2
        }
        $e = [CleanupInventoryEntryPs]::new()
        $e.Tier = [CleanupReportFastPs]::UnescapeTsv($f[1])
        $e.Service = [CleanupReportFastPs]::UnescapeTsv($f[2])
        $e.Kind = [CleanupReportFastPs]::UnescapeTsv($f[3])
        $e.Path = [CleanupReportFastPs]::UnescapeTsv($f[4])
        $e.LinkTarget = [CleanupReportFastPs]::UnescapeTsv($f[5])
        $e.OwnBytes = $own
        $e.AggBytes = $agg
        $e.Mtime = [CleanupReportFastPs]::UnescapeTsv($f[8])
        $e.Depth = $depth
        $target.Add($e)
        return 0
    }

    static [string] UnescapeTsv([string]$value) {
        if ([string]::IsNullOrEmpty($value)) { return '' }
        if ($value.IndexOf([char]92) -lt 0) { return $value }
        $sb = New-Object System.Text.StringBuilder
        for ($i = 0; $i -lt $value.Length; $i++) {
            $ch = $value[$i]
            if ($ch -eq [char]92 -and ($i + 1) -lt $value.Length) {
                $next = $value[$i + 1]
                if ($next -ceq [char]92) { [void]$sb.Append([char]92) }
                elseif ($next -ceq 't') { [void]$sb.Append([char]9) }
                elseif ($next -ceq 'n') { [void]$sb.Append([char]10) }
                elseif ($next -ceq 'r') { [void]$sb.Append([char]13) }
                else { [void]$sb.Append([char]92); [void]$sb.Append($next) }
                $i++
            }
            else {
                [void]$sb.Append($ch)
            }
        }
        return $sb.ToString()
    }

    static [string] FormatByteSize([long]$n) {
        if ($n -lt 0) { return '' }
        if ($n -lt 1024) { return ([string]$n + ' B') }
        $units = @('B', 'KB', 'MB', 'GB', 'TB', 'PB')
        $i = 1
        $d = [long]1024
        $r = [long]0
        $unused = [long]0
        while ($i -lt 5 -and [Math]::DivRem($n, $d, [ref]$r) -ge 1024) {
            $d = [long]($d * 1024)
            $i++
        }
        $q = [Math]::DivRem($n, $d, [ref]$r)
        $tenths = [long]($q * 10) + [Math]::DivRem([long]($r * 10 + ($d -shr 1)), $d, [ref]$unused)
        if ($tenths -ge 10240 -and $i -lt 5) {
            $d = [long]($d * 1024)
            $i++
            $q = [Math]::DivRem($n, $d, [ref]$r)
            $tenths = [long]($q * 10) + [Math]::DivRem([long]($r * 10 + ($d -shr 1)), $d, [ref]$unused)
        }
        $whole = [Math]::DivRem([long]$tenths, [long]10, [ref]$r)
        return [string]::Format([System.Globalization.CultureInfo]::InvariantCulture, '{0}.{1} {2}', $whole, $r, $units[$i])
    }

    static [string] ToExcelText([string]$text) {
        if ([string]::IsNullOrEmpty($text)) { return '' }
        if ($text.Length -gt 32767) {
            $text = $text.Substring(0, 32750) + '... (truncated)'
        }
        $lead = $text[0]
        if ($lead -eq '=' -or $lead -eq '+' -or $lead -eq '-' -or $lead -eq '@' -or $lead -eq "'") {
            if ($text.Length -ge 32767) {
                $text = $text.Substring(0, 32749) + '... (truncated)'
            }
            return "'" + $text
        }
        return $text
    }

    static [object] ToExcelDate([string]$text) {
        $parsed = [datetime]::MinValue
        if (-not [string]::IsNullOrEmpty($text) -and [datetime]::TryParseExact($text, 'yyyy-MM-dd HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)) {
            return $parsed.ToOADate()
        }
        return $null
    }

    static [string] GetLeaf([string]$path) {
        if ([string]::IsNullOrEmpty($path)) { return '' }
        $trim = $path.TrimEnd('/')
        if ($trim.Length -eq 0) { return '/' }
        $index = $trim.LastIndexOf('/')
        if ($index -lt 0) { return $trim }
        return $trim.Substring($index + 1)
    }

    static [string[]] TierServiceFromPath([string]$path) {
        if (-not [string]::IsNullOrEmpty($path)) {
            $m = [regex]::Match($path, '/(front|back)/logs/([^/]+)(/|$)', 'CultureInvariant')
            if ($m.Success) { return @($m.Groups[1].Value, $m.Groups[2].Value) }
        }
        return @('-', '-')
    }

    static [bool] KeepTreeEntry([object]$e, [int]$maxDepth, [bool]$dirsOnly) {
        if ($null -eq $e) { return $false }
        if ($maxDepth -ge 0 -and [int]$e.Depth -gt $maxDepth) { return $false }
        if ($dirsOnly -and [string]$e.Kind -cne 'D') { return $false }
        return $true
    }

    static [int] CountTreeRows([System.Collections.Generic.List[object]]$entries, [int]$maxDepth, [bool]$dirsOnly) {
        if ($null -eq $entries) { return 0 }
        $count = 0
        foreach ($e in $entries) {
            if ([CleanupReportFastPs]::KeepTreeEntry($e, $maxDepth, $dirsOnly)) { $count++ }
        }
        return $count
    }

    static [int] FillTreeChunk([System.Collections.Generic.List[object]]$entries, [int]$start, [int]$maxDepth, [bool]$dirsOnly, [object[,]]$chunk, [string[]]$labels, [ref]$next) {
        $capacity = $chunk.GetLength(0)
        $r = 0
        $i = $start
        for (; $i -lt $entries.Count -and $r -lt $capacity; $i++) {
            $e = $entries[$i]
            if (-not [CleanupReportFastPs]::KeepTreeEntry($e, $maxDepth, $dirsOnly)) { continue }
            $kind = [string]$e.Kind
            $size = [long]$e.OwnBytes
            if ($kind -ceq 'D') { $size = [long]$e.AggBytes }
            $kindLabel = $labels[3]
            if ($kind -ceq 'D') { $kindLabel = $labels[0] } elseif ($kind -ceq 'F') { $kindLabel = $labels[1] } elseif ($kind -ceq 'L') { $kindLabel = $labels[2] }
            $service = [string]$e.Service
            if ($service -ceq '-') { $service = $labels[4] }
            $leaf = [CleanupReportFastPs]::GetLeaf([string]$e.Path)
            $tree = $leaf
            if ([int]$e.Depth -gt 0) { $tree = (New-Object string ([char]32, ([int]$e.Depth * 2))) + $leaf }
            $chunk[$r, 0] = [double]$e.Depth
            $chunk[$r, 1] = [CleanupReportFastPs]::ToExcelText($kindLabel)
            $chunk[$r, 2] = [CleanupReportFastPs]::ToExcelText([string]$e.Tier)
            $chunk[$r, 3] = [CleanupReportFastPs]::ToExcelText($service)
            $chunk[$r, 4] = [CleanupReportFastPs]::ToExcelText($tree)
            $chunk[$r, 5] = [CleanupReportFastPs]::ToExcelText([string]$e.Path)
            $chunk[$r, 6] = [double]$size
            $chunk[$r, 7] = [CleanupReportFastPs]::FormatByteSize($size)
            $date = [CleanupReportFastPs]::ToExcelDate([string]$e.Mtime)
            if ($null -ne $date) { $chunk[$r, 8] = $date } else { $chunk[$r, 8] = [CleanupReportFastPs]::ToExcelText([string]$e.Mtime) }
            $chunk[$r, 9] = [CleanupReportFastPs]::ToExcelText([string]$e.LinkTarget)
            $r++
        }
        $next.Value = $i
        return $r
    }

    static [int] FillTargetChunk([System.Collections.Generic.List[string]]$paths, [int]$start, [System.Collections.Generic.Dictionary[string, object]]$index, [bool]$directorySize, [bool]$inventoryPresent,
        [object[,]]$chunk, [string[]]$labels, [long[]]$totals, [System.Collections.Generic.List[int]]$missingRows, [ref]$next) {
        $capacity = $chunk.GetLength(0)
        $r = 0
        $i = $start
        for (; $i -lt $paths.Count -and $r -lt $capacity; $i++) {
            $path = $paths[$i]
            $found = $null
            $e = $null
            if ($null -ne $path -and $index.TryGetValue($path, [ref]$found)) { $e = $found }
            $tier = '-'
            $service = $labels[0]
            $mtime = ''
            $note = ''
            $sizeCell = ''
            $sizeText = ''
            if ($null -ne $e) {
                $tier = [string]$e.Tier
                if ([string]$e.Service -cne '-') { $service = [string]$e.Service }
                $mtime = [string]$e.Mtime
                $bytes = [long]$e.OwnBytes
                if ($directorySize -or [string]$e.Kind -ceq 'D') { $bytes = [long]$e.AggBytes }
                $sizeCell = [double]$bytes
                $sizeText = [CleanupReportFastPs]::FormatByteSize($bytes)
                $totals[0] += [long]$e.OwnBytes
                $totals[1]++
            }
            else {
                $ts = [CleanupReportFastPs]::TierServiceFromPath($path)
                $tier = $ts[0]
                if ($ts[1] -cne '-') { $service = $ts[1] }
                if ($inventoryPresent) {
                    $note = $labels[1]
                    $missingRows.Add($i)
                }
                $totals[2]++
            }
            $chunk[$r, 0] = [CleanupReportFastPs]::ToExcelText($path)
            $chunk[$r, 1] = [CleanupReportFastPs]::ToExcelText($tier)
            $chunk[$r, 2] = [CleanupReportFastPs]::ToExcelText($service)
            $chunk[$r, 3] = $sizeCell
            $chunk[$r, 4] = $sizeText
            $date = [CleanupReportFastPs]::ToExcelDate($mtime)
            if ($null -ne $date) { $chunk[$r, 5] = $date } else { $chunk[$r, 5] = [CleanupReportFastPs]::ToExcelText($mtime) }
            $chunk[$r, 6] = [CleanupReportFastPs]::ToExcelText($note)
            $r++
        }
        $next.Value = $i
        return $r
    }
}

# 使う実装を決める。型は文字列で参照する (クラスを含むスクリプトでは、型リテラルが
# 解析時に解決されるため、Add-Type 前の型名を直接書けない)。
function Initialize-ReportFast {
    param([switch]$ForcePowerShell)
    $script:ReportFast = [CleanupReportFastPs]
    $script:ReportFastCompiled = $false
    if ($ForcePowerShell) {
        return
    }
    try {
        $type = 'CleanupReportFastV1' -as [type]
        if ($null -eq $type) {
            Add-Type -TypeDefinition $script:ReportFastSource -Language CSharp -ErrorAction Stop
            $type = 'CleanupReportFastV1' -as [type]
        }
        if ($null -ne $type) {
            $script:ReportFast = $type
            $script:ReportFastCompiled = $true
        }
    }
    catch {
        $script:ReportFast = [CleanupReportFastPs]
        $script:ReportFastCompiled = $false
    }
}

Initialize-ReportFast

function ConvertFrom-TsvEscaped {
    param([string]$Value)
    if ([string]::IsNullOrEmpty($Value)) {
        return ''
    }
    # ほとんどの値はエスケープを含まない。1 文字ずつのループを避ける
    if ($Value.IndexOf([char]92) -lt 0) {
        return $Value
    }
    $sb = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $Value.Length; $i++) {
        $ch = $Value[$i]
        if ($ch -eq '\' -and ($i + 1) -lt $Value.Length) {
            $next = $Value[$i + 1]
            switch -CaseSensitive ($next) {
                '\' { [void]$sb.Append('\') }
                't' { [void]$sb.Append("`t") }
                'n' { [void]$sb.Append("`n") }
                'r' { [void]$sb.Append("`r") }
                default {
                    [void]$sb.Append('\')
                    [void]$sb.Append($next)
                }
            }
            $i++
        }
        else {
            [void]$sb.Append($ch)
        }
    }
    return $sb.ToString()
}

# .NET のプロセス作業ディレクトリと PowerShell の現在位置は Set-Location 後に異なる。
# 未作成の出力先も [] を含むパスも、ワイルドカードを展開せずに解決する。
function Resolve-ReportFilePath {
    param([string]$Path)
    return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
}

function Read-Utf8TextFile {
    param([string]$Path)
    $bytes = [System.IO.File]::ReadAllBytes((Resolve-ReportFilePath $Path))
    $offset = 0
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        $offset = 3
    }
    $utf8 = New-Object System.Text.UTF8Encoding $false
    return $utf8.GetString($bytes, $offset, $bytes.Length - $offset)
}

function Format-ByteSize {
    param($Bytes)
    if ($null -eq $Bytes -or "$Bytes" -eq '') {
        return ''
    }
    $n = [int64]0
    try {
        $n = [int64]$Bytes
    }
    catch {
        return ''
    }
    if ($n -lt 0) {
        return ''
    }
    if ($n -lt 1024) {
        return ([string]$n + ' B')
    }
    # cleanup_logs.sh の human_bytes と同じ。表示する単位で、元のバイト数から 1 回で
    # 小数第 1 位へ四捨五入する (単位ごとに切り捨ててから丸めると 0.1 ずれることがある)。
    # 1024.0 になったら次の単位へ繰り上げる。double を使わず整数だけで計算する。
    $i = 1
    $d = [int64]1024
    $r = [int64]0
    $unused = [int64]0
    while ($i -lt 5 -and [Math]::DivRem($n, $d, [ref]$r) -ge 1024) {
        $d = [int64]($d * 1024)
        $i++
    }
    $q = [Math]::DivRem($n, $d, [ref]$r)
    $tenths = [int64]($q * 10) + [Math]::DivRem([int64]($r * 10 + ($d -shr 1)), $d, [ref]$unused)
    if ($tenths -ge 10240 -and $i -lt 5) {
        $d = [int64]($d * 1024)
        $i++
        $q = [Math]::DivRem($n, $d, [ref]$r)
        $tenths = [int64]($q * 10) + [Math]::DivRem([int64]($r * 10 + ($d -shr 1)), $d, [ref]$unused)
    }
    $whole = [Math]::DivRem([int64]$tenths, [int64]10, [ref]$r)
    return [string]::Format([System.Globalization.CultureInfo]::InvariantCulture, '{0}.{1} {2}', $whole, $r, $script:ByteUnits[$i])
}

$script:ByteUnits = @('B', 'KB', 'MB', 'GB', 'TB', 'PB')

function ConvertTo-ExcelText {
    param($Value)
    if ($null -eq $Value) {
        return ''
    }
    $text = [string]$Value
    if ($text.Length -gt 32767) {
        $text = $text.Substring(0, 32750) + '... (truncated)'
    }
    if ($text.Length -gt 0) {
        $lead = $text[0]
        # 先頭の ' は Excel が接頭辞として消すため、もう 1 つ付けて文字どおり残す
        if ($lead -eq '=' -or $lead -eq '+' -or $lead -eq '-' -or $lead -eq '@' -or $lead -eq "'") {
            if ($text.Length -ge 32767) {
                $text = $text.Substring(0, 32749) + '... (truncated)'
            }
            return "'" + $text
        }
    }
    return $text
}

# パスを鍵にする集合と辞書。Linux のパスは大文字と小文字を区別するため、
# 大文字小文字を区別しない PowerShell のハッシュテーブルでは別のファイルが衝突する。
function New-OrdinalSet {
    return , (New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal))
}

function New-OrdinalMap {
    return , (New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal))
}

# 更新日時の列の表示形式。値は Excel の日時 (シリアル値) として書く (ToExcelDate)。
# 文字列のまま書くと Excel が勝手に日時へ変換し、秒が消えたり ##### 表示になったりする。
$script:ExcelDateTimeFormat = 'yyyy-mm-dd hh:mm:ss'

function Get-UnixLeaf {
    param([string]$Path)
    if ([string]::IsNullOrEmpty($Path)) {
        return ''
    }
    $trim = $Path.TrimEnd('/')
    if ($trim.Length -eq 0) {
        return '/'
    }
    $index = $trim.LastIndexOf('/')
    if ($index -lt 0) {
        return $trim
    }
    return $trim.Substring($index + 1)
}

function Get-TierServiceFromPath {
    param([string]$Path)
    $result = @{ Tier = '-'; Service = '-' }
    if ($Path -cmatch '/(front|back)/logs/([^/]+)(/|$)') {
        $result.Tier = $Matches[1]
        $result.Service = $Matches[2]
    }
    return $result
}

function Test-CautionText {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) {
        return $false
    }
    return [bool]($Text -match '注意|警告|失敗|スキップ|キャンセル|中断|ディレクトリなし|未走査|循環|存在しません|解決不可|取得失敗|サイズ情報なし|未集計')
}

function ConvertTo-Int64OrNull {
    param($Text)
    $number = [int64]0
    if ([int64]::TryParse([string]$Text, [ref]$number)) {
        return $number
    }
    return $null
}

function Get-HeaderInt {
    param(
        $Headers,
        [string]$Key
    )
    if (-not $Headers.Contains($Key)) {
        return $null
    }
    $text = [string]$Headers[$Key]
    $matched = [regex]::Match($text, '(\d+)')
    if (-not $matched.Success) {
        return $null
    }
    return [int64]$matched.Groups[1].Value
}

function Get-ReportSectionName {
    param([string]$Title)
    if ($Title -like '検出された current*') { return 'current' }
    if ($Title -eq '多段リンクの途中') { return 'intermediatelinks' }
    if ($Title -like 'サービス別*') { return 'services' }
    if ($Title -eq '削除前のディスク容量') { return 'diskbefore' }
    if ($Title -eq '削除後のディスク容量') { return 'diskafter' }
    if ($Title -like '削除対象ファイル一覧*') { return 'files' }
    if ($Title -like '削除対象ディレクトリ一覧*') { return 'dirs' }
    if ($Title -eq '削除実行結果') { return 'result' }
    if ($Title -eq 'スキャン警告詳細') { return 'scandetails' }
    if ($Title -eq '削除失敗・スキップ詳細') { return 'deleteissues' }
    if ($Title -eq '保護範囲の注意') { return 'protection' }
    return 'ignore'
}

function Split-TsvFields {
    param([string]$Line)
    $parts = $Line.Split([char]9)
    $fields = New-Object System.Collections.Generic.List[string]
    foreach ($part in $parts) {
        [void]$fields.Add((ConvertFrom-TsvEscaped ([string]$part)))
    }
    return , $fields
}

function Get-InventoryDepthLimit {
    param($Report)
    if ($Report.InventoryHeaders.ContainsKey('max_depth')) {
        $value = [string]$Report.InventoryHeaders['max_depth']
        if (-not [string]::IsNullOrEmpty($value) -and $value -ne 'unlimited') {
            return $value
        }
    }
    return $null
}

function Add-InventoryRecord {
    param(
        $Report,
        [string]$Line
    )
    $fields = Split-TsvFields $Line
    if ($fields.Count -eq 0) {
        return
    }
    switch ($fields[0]) {
        'H' {
            if ($fields.Count -ge 3) {
                $Report.InventoryHeaders[$fields[1]] = $fields[2]
            }
        }
        'S' {
            if ($fields.Count -lt 10) {
                [void]$Report.ParseNotes.Add('サービス行の列数が不足しているため読み飛ばしました。')
                return
            }
            $bytes = ConvertTo-Int64OrNull $fields[5]
            $sFiles = ConvertTo-Int64OrNull $fields[6]
            $sDirs = ConvertTo-Int64OrNull $fields[7]
            $sLinks = ConvertTo-Int64OrNull $fields[8]
            $sOthers = ConvertTo-Int64OrNull $fields[9]
            if ($null -eq $bytes -or $bytes -lt 0 -or $null -eq $sFiles -or $sFiles -lt 0 -or $null -eq $sDirs -or $sDirs -lt 0 -or $null -eq $sLinks -or $sLinks -lt 0 -or $null -eq $sOthers -or $sOthers -lt 0) {
                [void]$Report.ParseNotes.Add("サービス行の数値を読めませんでした: $($fields[3])")
                return
            }
            [void]$Report.InventoryServices.Add([pscustomobject]@{
                    Tier    = $fields[1]
                    Service = $fields[2]
                    Path    = $fields[3]
                    Exists  = ($fields[4] -eq '1')
                    Bytes   = $bytes
                    Files   = [int]$sFiles
                    Dirs    = [int]$sDirs
                    Links   = [int]$sLinks
                    Others  = [int]$sOthers
                })
        }
        'E' {
            # 通常は ConvertFrom-CleanupReportText が直接読む。どの経路でも同じ型の行にする
            $status = $script:ReportFast::AddEntryLine($Line, $Report.InventoryEntries)
            if ($status -eq 1) {
                [void]$Report.ParseNotes.Add('構造行の列数が不足しているため読み飛ばしました。')
            }
            elseif ($status -eq 2) {
                [void]$Report.ParseNotes.Add("構造行の数値を読めませんでした: $($fields[4])")
            }
        }
    }
}

function New-CleanupReport {
    $deletion = [pscustomobject]@{
        Present        = $false
        FinishedAt     = ''
        InterruptedAt  = ''
        Status         = ''
        UncountedChunk = ''
        FilesDeleted   = $null
        FilesSkipped   = $null
        FilesFailed    = $null
        DirsDeleted    = $null
        DirsSkipped    = $null
        DirsFailed     = $null
    }
    return [pscustomobject]@{
        Title              = ''
        Headers            = [ordered]@{}
        CurrentLinks       = New-Object System.Collections.Generic.List[object]
        IntermediateLinks  = New-Object System.Collections.Generic.List[object]
        ServiceSummaries   = New-Object System.Collections.Generic.List[object]
        DiskBefore         = New-Object System.Collections.Generic.List[string]
        DiskAfter          = New-Object System.Collections.Generic.List[string]
        DeleteFiles        = New-Object System.Collections.Generic.List[string]
        DeleteDirs         = New-Object System.Collections.Generic.List[string]
        InventoryHeaders   = @{}
        InventoryServices  = New-Object System.Collections.Generic.List[object]
        InventoryEntries   = New-Object System.Collections.Generic.List[object]
        ScanWarningDetails = New-Object System.Collections.Generic.List[string]
        ProtectionNotes    = New-Object System.Collections.Generic.List[string]
        DeleteIssues       = New-Object System.Collections.Generic.List[object]
        Deletion           = $deletion
        ParseNotes         = New-Object System.Collections.Generic.List[string]
        Warnings           = @()
        Analytics          = $null
    }
}

function Add-PreambleLine {
    param(
        $Report,
        [string]$Line,
        [ref]$LastLabel
    )
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    if ($Line -match '^=+$') {
        return
    }
    # 「削除対象ディレクトリ総数: 3 件」のように、表示幅をそろえた結果コロンの前に
    # 空白が無い見出しもある。行頭が空白の行は前の見出しの続きとして扱う。
    if ($Line -match '^(?<label>[^\s:][^:]*?)\s*:\s*(?<value>.*)$') {
        $label = $Matches['label'].Trim()
        $value = $Matches['value']
        if ($Report.Headers.Contains($label)) {
            $Report.Headers[$label] = [string]$Report.Headers[$label] + "`n" + $value
        }
        else {
            $Report.Headers[$label] = $value
        }
        $LastLabel.Value = $label
        return
    }
    if ($Line -match '^\s+\S' -and -not [string]::IsNullOrEmpty([string]$LastLabel.Value)) {
        $label = [string]$LastLabel.Value
        $Report.Headers[$label] = [string]$Report.Headers[$label] + "`n" + $Line.Trim()
        return
    }
    if ($Line -match 'レポート') {
        $Report.Title = $Line.Trim()
    }
}

function Add-CurrentLinkLine {
    param($Report, [string]$Line)
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    if ($Line -match '^\s*\(.*検出されませんでした\)\s*$') {
        return
    }
    if ($Line -notmatch '^\s*(.+?)\s+->\s+(.+)$') {
        return
    }
    $link = ConvertFrom-TsvEscaped ($Matches[1].Trim())
    $target = ConvertFrom-TsvEscaped ($Matches[2].TrimEnd([char]13))
    # パス中の「循環」だけでは警告にしない。シェルが付ける括弧書きだけを警告にする。
    $warning = [bool]($target -match '(?:^|\s)\((循環シンボリックリンク|リンク先が存在しません|解決不可)')
    [void]$Report.CurrentLinks.Add([pscustomobject]@{
            Link    = $link
            Target  = $target
            Warning = $warning
            Raw     = ($link + ' -> ' + $target)
        })
}

function Add-IntermediateLinkLine {
    param($Report, [string]$Line)
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    $trim = $Line.Trim()
    if ($trim -eq '(なし)') {
        return
    }
    if ($Line -notmatch '^\s*(.+?)\s+->\s+(.+)$') {
        return
    }
    $link = ConvertFrom-TsvEscaped ($Matches[1].Trim())
    $target = ConvertFrom-TsvEscaped ($Matches[2].Trim())
    [void]$Report.IntermediateLinks.Add([pscustomobject]@{
            Link   = $link
            Target = $target
            Raw    = ($link + ' -> ' + $target)
        })
}

function Add-ServiceSummaryLine {
    param($Report, [string]$Line)
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    if ($Line -match '^[\s\-]+$') {
        return
    }
    if ($Line -notmatch '^(?<path>.*)\s{2,}(?<total>\d+)\s+件\s+(?<nonmid>\d+)\s+件\s+(?<mid>\d+)\s+件\s+(?<dirs>\d+)\s+件(?<note>.*)$') {
        return
    }
    $path = $Matches['path'].TrimEnd()
    [void]$Report.ServiceSummaries.Add([pscustomobject]@{
            Path        = $path
            TotalFiles  = [int]$Matches['total']
            NonMidFiles = [int]$Matches['nonmid']
            MidFiles    = [int]$Matches['mid']
            EmptyDirs   = [int]$Matches['dirs']
            Note        = ([string]$Matches['note']).Trim()
            IsTotal     = ($path.Trim() -eq '合計')
        })
}

function Add-ScanDetailLine {
    param($Report, [string]$Line)
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    $trim = $Line.Trim()
    if ($trim -eq '(なし)') {
        return
    }
    [void]$Report.ScanWarningDetails.Add((ConvertFrom-TsvEscaped $trim))
}

function Add-ProtectionNoteLine {
    param($Report, [string]$Line)
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    $trim = $Line.Trim()
    if ($trim -eq '(なし)') {
        return
    }
    # 「※ これはスキャンエラーではありません...」のような補足行はパス記録として数えない
    if ($trim -match 'スキャンエラーではありません' -and $trim -notmatch '->') {
        return
    }
    [void]$Report.ProtectionNotes.Add((ConvertFrom-TsvEscaped $trim))
}

function Add-DeleteIssueLine {
    param($Report, [string]$Line)
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    # パス末尾の空白は名前の一部になり得る。CR だけ外す。
    $trim = $Line.TrimEnd([char]13)
    if ([string]::IsNullOrWhiteSpace($trim)) {
        return
    }
    $trimmedAll = $trim.Trim()
    if ($trimmedAll -eq '(なし)' -or $trimmedAll -match '^=+$') {
        return
    }
    $fields = Split-TsvFields $trim
    if ($fields.Count -lt 3) {
        [void]$Report.ParseNotes.Add('削除失敗・スキップ詳細の列数が不足しているため読み飛ばしました。')
        return
    }
    # 4 列目 (理由) は新しい形式だけにある
    $reason = ''
    if ($fields.Count -ge 4) {
        $reason = [string]$fields[3]
    }
    [void]$Report.DeleteIssues.Add([pscustomobject]@{
            Kind   = [string]$fields[0]
            Status = [string]$fields[1]
            Path   = [string]$fields[2]
            Reason = $reason
        })
}

function Add-DeletionResultLine {
    param($Report, [string]$Line)
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    if ($Line -match '^=+$') {
        return
    }
    $Report.Deletion.Present = $true
    if ($Line -match '^削除完了日時\s*:\s*(.*)$') {
        $Report.Deletion.FinishedAt = $Matches[1].Trim()
        return
    }
    if ($Line -match '^中断日時\s*:\s*(.*)$') {
        $Report.Deletion.InterruptedAt = $Matches[1].Trim()
        return
    }
    if ($Line -match '^ステータス\s*:\s*(.*)$') {
        $Report.Deletion.Status = $Matches[1].Trim()
        return
    }
    if ($Line -match '^未集計チャンク\s*:\s*(.*)$') {
        $Report.Deletion.UncountedChunk = $Matches[1].Trim()
        return
    }
    if ($Line -match '^削除済みファイル数\s*:\s*(\d+)\s*件\s*\(スキップ:\s*(\d+)\s*件,\s*失敗:\s*(\d+)\s*件\)') {
        $Report.Deletion.FilesDeleted = [int]$Matches[1]
        $Report.Deletion.FilesSkipped = [int]$Matches[2]
        $Report.Deletion.FilesFailed = [int]$Matches[3]
        return
    }
    if ($Line -match '^削除済みディレクトリ数\s*:\s*(\d+)\s*件\s*\(スキップ:\s*(\d+)\s*件,\s*失敗:\s*(\d+)\s*件\)') {
        $Report.Deletion.DirsDeleted = [int]$Matches[1]
        $Report.Deletion.DirsSkipped = [int]$Matches[2]
        $Report.Deletion.DirsFailed = [int]$Matches[3]
    }
}

function Add-CleanupWarnings {
    param($Report)
    $list = New-Object System.Collections.Generic.List[string]
    if ($Report.ScanWarningDetails.Count -gt 0) {
        foreach ($detail in $Report.ScanWarningDetails) {
            [void]$list.Add("スキャン警告: $detail")
        }
    }
    else {
        $scan = Get-HeaderInt $Report.Headers 'スキャン警告件数'
        if ($null -ne $scan -and $scan -gt 0) {
            [void]$list.Add("スキャン警告が $scan 件あります。詳細はレポートに残っていません。")
        }
    }
    foreach ($link in $Report.CurrentLinks) {
        if ($link.Warning) {
            [void]$list.Add("currentリンクの注意: $($link.Raw)")
        }
    }
    foreach ($note in $Report.ProtectionNotes) {
        [void]$list.Add("保護範囲（エラーではない）: $note")
    }
    $seenMissing = New-OrdinalSet
    foreach ($svc in $Report.ServiceSummaries) {
        if ($svc.IsTotal) {
            continue
        }
        if ($svc.Note -match 'ディレクトリなし') {
            if ($seenMissing.Add([string]$svc.Path)) {
                [void]$list.Add("ディレクトリなし: $($svc.Path)")
            }
        }
        elseif ($svc.Note -match '別FSのため未走査') {
            if ($seenMissing.Add([string]$svc.Path)) {
                [void]$list.Add("別FSのため未走査: $($svc.Path)")
            }
        }
        elseif ($svc.Note -match 'リンク異常のため未走査') {
            if ($seenMissing.Add([string]$svc.Path)) {
                [void]$list.Add("リンク異常のため未走査: $($svc.Path)")
            }
        }
    }
    foreach ($inv in $Report.InventoryServices) {
        if ((-not $inv.Exists) -and $seenMissing.Add([string]$inv.Path)) {
            [void]$list.Add("ディレクトリなし: $($inv.Path)")
        }
    }
    foreach ($line in @($Report.DiskBefore + $Report.DiskAfter)) {
        if ($line -match '注意|取得失敗') {
            [void]$list.Add("ディスク容量: $($line.Trim())")
        }
    }
    $deletion = $Report.Deletion
    if ($deletion.Present) {
        if ($null -ne $deletion.FilesFailed -and $deletion.FilesFailed -gt 0) {
            [void]$list.Add("ファイル削除の失敗: $($deletion.FilesFailed) 件")
        }
        if ($null -ne $deletion.DirsFailed -and $deletion.DirsFailed -gt 0) {
            [void]$list.Add("ディレクトリ削除の失敗: $($deletion.DirsFailed) 件")
        }
        if ($null -ne $deletion.FilesSkipped -and $deletion.FilesSkipped -gt 0) {
            [void]$list.Add("ファイル削除のスキップ: $($deletion.FilesSkipped) 件")
        }
        if ($null -ne $deletion.DirsSkipped -and $deletion.DirsSkipped -gt 0) {
            [void]$list.Add("ディレクトリ削除のスキップ: $($deletion.DirsSkipped) 件")
        }
        if (-not [string]::IsNullOrWhiteSpace([string]$deletion.UncountedChunk)) {
            [void]$list.Add("削除未集計チャンク: $($deletion.UncountedChunk)")
        }
        # 失敗とスキップは上で件数として出している。ここは削除が最後まで行われなかった場合だけ
        if ($deletion.Status -match 'キャンセル|中断') {
            [void]$list.Add("削除ステータス: $($deletion.Status)")
        }
    }
    foreach ($note in $Report.ParseNotes) {
        [void]$list.Add($note)
    }
    $Report.Warnings = @($list)
}

function Get-ExportSheetCatalog {
    return @(
        [pscustomobject]@{ Key = 'Overview'; Name = '概要'; Description = '実行情報・集計・注意・所見' }
        [pscustomobject]@{ Key = 'Analysis'; Name = '分析'; Description = '整合・品質・保持内訳・経過日数・上位20件' }
        [pscustomobject]@{ Key = 'Services'; Name = 'ECSサービス'; Description = 'サービス別サイズ・件数・削除見込' }
        [pscustomobject]@{ Key = 'Tree'; Name = 'ディレクトリ構造'; Description = '全ファイル・ディレクトリの階層一覧' }
        [pscustomobject]@{ Key = 'Disk'; Name = 'ディスク容量'; Description = '削除前後の df / du 出力' }
        [pscustomobject]@{ Key = 'DeleteFiles'; Name = '削除対象ファイル'; Description = '削除対象ファイルの一覧とサイズ' }
        [pscustomobject]@{ Key = 'DeleteDirs'; Name = '削除対象ディレクトリ'; Description = '削除対象ディレクトリの一覧とサイズ' }
        [pscustomobject]@{ Key = 'CurrentLinks'; Name = 'currentリンク'; Description = '検出された current シンボリックリンク' }
        [pscustomobject]@{ Key = 'Result'; Name = '削除結果'; Description = '削除結果および失敗・スキップ詳細' }
    )
}

function New-ExportOptions {
    param(
        [int]$TreeMaxDepth = -1,
        [bool]$TreeDirsOnly = $false,
        [bool]$SkipTreeSheet = $false,
        [bool]$SkipDeleteTargetSheets = $false,
        [bool]$SkipAnalytics = $false,
        [bool]$SkipPageSetup = $false,
        [bool]$SkipConditionalFormatting = $false,
        [string[]]$SkipSheets = @(),
        [hashtable]$IncludeSheets = $null
    )
    if ($TreeMaxDepth -lt -1) {
        throw "最大深さは 0 以上の整数（または無制限の -1）を指定してください: $TreeMaxDepth"
    }
    $catalog = Get-ExportSheetCatalog
    $map = [ordered]@{}
    $nameToKey = @{}
    foreach ($item in $catalog) {
        $map[$item.Key] = $true
        $nameToKey[$item.Key.ToLowerInvariant()] = $item.Key
        $nameToKey[$item.Name] = $item.Key
    }
    if ($null -ne $IncludeSheets) {
        foreach ($key in @($IncludeSheets.Keys)) {
            $lookup = [string]$key
            if ($map.Contains($lookup)) {
                $map[$lookup] = [bool]$IncludeSheets[$key]
            }
            elseif ($nameToKey.ContainsKey($lookup)) {
                $map[$nameToKey[$lookup]] = [bool]$IncludeSheets[$key]
            }
            elseif ($nameToKey.ContainsKey($lookup.ToLowerInvariant())) {
                $map[$nameToKey[$lookup.ToLowerInvariant()]] = [bool]$IncludeSheets[$key]
            }
        }
    }
    if ($SkipTreeSheet) {
        $map['Tree'] = $false
    }
    if ($SkipDeleteTargetSheets) {
        $map['DeleteFiles'] = $false
        $map['DeleteDirs'] = $false
    }
    foreach ($skipItem in ($SkipSheets -split ',')) {
        if ([string]::IsNullOrWhiteSpace([string]$skipItem)) {
            continue
        }
        $trimmed = ([string]$skipItem).Trim()
        if ($nameToKey.ContainsKey($trimmed)) {
            $map[$nameToKey[$trimmed]] = $false
        }
        elseif ($nameToKey.ContainsKey($trimmed.ToLowerInvariant())) {
            $map[$nameToKey[$trimmed.ToLowerInvariant()]] = $false
        }
        else {
            throw "不明なシート指定です: $trimmed"
        }
    }
    if ($SkipAnalytics) {
        $map['Analysis'] = $false
    }
    return [pscustomobject]@{
        TreeMaxDepth              = $TreeMaxDepth
        TreeDirsOnly              = $TreeDirsOnly
        IncludeSheets             = $map
        SkipAnalytics             = $SkipAnalytics
        SkipPageSetup             = $SkipPageSetup
        SkipConditionalFormatting = $SkipConditionalFormatting
    }
}

function Test-HasCustomExportOptions {
    param($Options)
    if ($null -eq $Options) {
        return $false
    }
    if ([int]$Options.TreeMaxDepth -ge 0) { return $true }
    if ([bool]$Options.TreeDirsOnly) { return $true }
    if ([bool]$Options.SkipAnalytics) { return $true }
    if ([bool]$Options.SkipPageSetup) { return $true }
    if ([bool]$Options.SkipConditionalFormatting) { return $true }
    foreach ($item in (Get-ExportSheetCatalog)) {
        if (-not [bool]$Options.IncludeSheets[$item.Key]) {
            return $true
        }
    }
    return $false
}

function Get-ExportOptionsSummaryLines {
    param($Options)
    $lines = New-Object System.Collections.Generic.List[string]
    if ($null -eq $Options) {
        return @()
    }
    $skippedSheets = New-Object System.Collections.Generic.List[string]
    foreach ($item in (Get-ExportSheetCatalog)) {
        if (-not [bool]$Options.IncludeSheets[$item.Key]) {
            [void]$skippedSheets.Add($item.Name)
        }
    }
    if ([bool]$Options.IncludeSheets['Tree']) {
        $treeNotes = New-Object System.Collections.Generic.List[string]
        if ([int]$Options.TreeMaxDepth -ge 0) {
            [void]$treeNotes.Add("最大深さ $([int]$Options.TreeMaxDepth) まで")
        }
        if ([bool]$Options.TreeDirsOnly) {
            [void]$treeNotes.Add('ディレクトリのみ（ファイル行を除外）')
        }
        if ($treeNotes.Count -gt 0) {
            [void]$lines.Add('ディレクトリ構造シートの抽出条件: ' + ($treeNotes -join ' / ') + '（分析・集計の数値は元レポート全体から計算しています）。')
        }
    }
    if ($skippedSheets.Count -gt 0) {
        [void]$lines.Add('出力をスキップしたシート: ' + ($skippedSheets -join '、'))
    }
    $skippedSteps = New-Object System.Collections.Generic.List[string]
    if ([bool]$Options.SkipAnalytics) {
        [void]$skippedSteps.Add('詳細分析の集計')
    }
    if ([bool]$Options.SkipPageSetup) {
        [void]$skippedSteps.Add('印刷設定（ページ設定）')
    }
    if ([bool]$Options.SkipConditionalFormatting) {
        [void]$skippedSteps.Add('条件付き書式・オートフィルタ')
    }
    if ($skippedSteps.Count -gt 0) {
        [void]$lines.Add('スキップした工程: ' + ($skippedSteps -join '、'))
    }
    return @($lines)
}

function Test-CancelRequested {
    param($ProgressState)
    if ($null -eq $ProgressState) {
        return $false
    }
    if ($ProgressState -is [hashtable] -and $ProgressState.ContainsKey('CancelRequested')) {
        return [bool]$ProgressState['CancelRequested']
    }
    return $false
}

function Assert-NotCancelled {
    param($ProgressState)
    if (Test-CancelRequested -ProgressState $ProgressState) {
        throw (New-Object System.OperationCanceledException 'ユーザーにより処理が中止されました。')
    }
}

function Write-ConvertProgress {
    param(
        [string]$Message,
        [int]$Percent = -1,
        $ProgressState = $null
    )
    $stamp = Get-Date -Format 'HH:mm:ss'
    $formatted = ''
    if ($Percent -ge 0) {
        $clamped = [Math]::Min(100, [Math]::Max(0, $Percent))
        $formatted = '[{0}] [{1,3}%] {2}' -f $stamp, $clamped, $Message
    }
    else {
        $formatted = '[{0}] {1}' -f $stamp, $Message
    }
    if ($null -ne $ProgressState -and $ProgressState -is [hashtable]) {
        $ProgressState['Status'] = $Message
        if ($Percent -ge 0) {
            $ProgressState['Percent'] = [Math]::Min(100, [Math]::Max(0, $Percent))
        }
        if ($ProgressState.ContainsKey('Logs') -and $null -ne $ProgressState['Logs']) {
            $ProgressState['Logs'].Enqueue($formatted)
        }
    }
    else {
        Write-Host $formatted
    }
}

function Format-DurationJa {
    param(
        [double]$Seconds,
        [switch]$AllowSubSecond
    )
    if ($Seconds -lt 0) {
        $Seconds = 0
    }
    if ($AllowSubSecond -and $Seconds -lt 1.0) {
        return '1 秒未満'
    }
    $rounded = [int][Math]::Max(1, [Math]::Round($Seconds))
    if ($rounded -lt 60) {
        return ('約 {0} 秒' -f $rounded)
    }
    $hours = [int][Math]::Floor($rounded / 3600)
    $minutes = [int][Math]::Floor(($rounded % 3600) / 60)
    $secs = [int]($rounded % 60)
    if ($hours -gt 0) {
        if ($minutes -gt 0) {
            return ('約 {0} 時間 {1} 分' -f $hours, $minutes)
        }
        return ('約 {0} 時間' -f $hours)
    }
    if ($secs -gt 0) {
        return ('約 {0} 分 {1} 秒' -f $minutes, $secs)
    }
    return ('約 {0} 分' -f $minutes)
}

function Get-CleanupReportPreview {
    param(
        [string]$Path,
        $ProgressState = $null
    )
    Set-StrictMode -Version 2.0
    if ([string]::IsNullOrWhiteSpace($Path)) {
        throw '入力ファイルを指定してください。'
    }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "入力ファイルが見つかりません: $Path"
    }
    $fullPath = Resolve-ReportFilePath $Path
    $fileInfo = New-Object System.IO.FileInfo $fullPath
    $depthAll = @{}
    $depthDirs = @{}
    $totalLines = 0
    $inventoryEntryCount = 0
    $inventoryDirCount = 0
    $serviceCount = 0
    $summaryServiceCount = 0
    $deleteFileCount = 0
    $deleteDirCount = 0
    $deleteIssueCount = 0
    $currentLinkCount = 0
    $diskLineCount = 0
    $maxObservedDepth = -1
    $reportMaxDepth = $null
    $executedAt = ''
    $baseDir = ''
    $executionMode = ''

    if ($script:ReportFastCompiled) {
        $prefixes = [string[]]@(
            '実行日時',
            '対象ベースディレクトリ',
            '実行モード',
            '検出された current',
            'サービス別',
            '削除前のディスク容量',
            '削除後のディスク容量',
            '削除対象ファイル一覧',
            '削除対象ディレクトリ一覧',
            '削除失敗・スキップ詳細',
            '合計',
            '件',
            '(なし)'
        )
        $csScan = $script:ReportFast::ScanReportPreview($fullPath, $prefixes, $ProgressState)
        $totalLines = [int]$csScan.TotalLines
        $inventoryEntryCount = [int]$csScan.InventoryEntryCount
        $inventoryDirCount = [int]$csScan.InventoryDirCount
        $serviceCount = [int]$csScan.ServiceCount
        $summaryServiceCount = [int]$csScan.SummaryServiceCount
        $deleteFileCount = [int]$csScan.DeleteFileCount
        $deleteDirCount = [int]$csScan.DeleteDirCount
        $deleteIssueCount = [int]$csScan.DeleteIssueCount
        $currentLinkCount = [int]$csScan.CurrentLinkCount
        $diskLineCount = [int]$csScan.DiskLineCount
        $maxObservedDepth = [int]$csScan.MaxObservedDepth
        $reportMaxDepth = $csScan.ReportMaxDepth
        $executedAt = [string]$csScan.ExecutedAt
        $baseDir = [string]$csScan.BaseDir
        $executionMode = [string]$csScan.ExecutionMode
        foreach ($kv in $csScan.DepthCountsAll.GetEnumerator()) { $depthAll[[int]$kv.Key] = [int]$kv.Value }
        foreach ($kv in $csScan.DepthCountsDirs.GetEnumerator()) { $depthDirs[[int]$kv.Key] = [int]$kv.Value }
    }
    else {
        $section = 'preamble'
        $inInventory = $false
        $utf8 = New-Object System.Text.UTF8Encoding $false
        $reader = New-Object System.IO.StreamReader ($fullPath, $utf8, $true, 65536)
        try {
            while ($null -ne ($line = $reader.ReadLine())) {
                $totalLines++
                if (($totalLines % 5000) -eq 0) {
                    Assert-NotCancelled -ProgressState $ProgressState
                }
                if ($totalLines -eq 1 -and $line.Length -gt 0 -and $line[0] -eq [char]0xFEFF) {
                    $line = $line.Substring(1)
                }
                if ($line -eq 'INVENTORY_TSV_BEGIN') {
                    $inInventory = $true
                    continue
                }
                if ($line -eq 'INVENTORY_TSV_END') {
                    $inInventory = $false
                    continue
                }
                if ($inInventory) {
                    if ($line.Length -lt 2 -or $line[0] -eq '#') {
                        continue
                    }
                    if ($line.StartsWith("E`t")) {
                        $parts = $line.Split([char]9)
                        if ($parts.Length -ge 10) {
                            $depthVal = 0
                            if ([int]::TryParse($parts[9], [ref]$depthVal)) {
                                $inventoryEntryCount++
                                if ($depthVal -gt $maxObservedDepth) {
                                    $maxObservedDepth = $depthVal
                                }
                                if ($depthAll.ContainsKey($depthVal)) {
                                    $depthAll[$depthVal] = [int]$depthAll[$depthVal] + 1
                                }
                                else {
                                    $depthAll[$depthVal] = 1
                                }
                                if ($parts[3] -eq 'D') {
                                    $inventoryDirCount++
                                    if ($depthDirs.ContainsKey($depthVal)) {
                                        $depthDirs[$depthVal] = [int]$depthDirs[$depthVal] + 1
                                    }
                                    else {
                                        $depthDirs[$depthVal] = 1
                                    }
                                }
                            }
                        }
                    }
                    elseif ($line.StartsWith("S`t")) {
                        $serviceCount++
                    }
                    elseif ($line.StartsWith("H`tmax_depth`t")) {
                        $parts = $line.Split([char]9)
                        if ($parts.Length -ge 3 -and -not [string]::IsNullOrWhiteSpace($parts[2]) -and $parts[2] -ne 'unlimited') {
                            $reportMaxDepth = $parts[2].Trim()
                        }
                    }
                    continue
                }
                if ($line.Length -gt 2 -and $line[0] -eq '[' -and $line.TrimEnd().EndsWith(']')) {
                    $title = $line.Trim()
                    $title = $title.Substring(1, $title.Length - 2)
                    $section = Get-ReportSectionName $title
                    continue
                }
                switch ($section) {
                    'preamble' {
                        if ($line -match '^実行日時\s*:\s*(.*)$') { $executedAt = $Matches[1].Trim() }
                        elseif ($line -match '^対象ベースディレクトリ\s*:\s*(.*)$') { $baseDir = $Matches[1].Trim() }
                        elseif ($line -match '^実行モード\s*:\s*(.*)$') { $executionMode = $Matches[1].Trim() }
                    }
                    'current' {
                        if ($line -match '->') { $currentLinkCount++ }
                    }
                    'services' {
                        if ($line -match '\s{2,}\d+\s+件\s+\d+\s+件' -and $line -notmatch '^\s*合計\s{2,}') {
                            $summaryServiceCount++
                        }
                    }
                    'diskbefore' {
                        if (-not [string]::IsNullOrWhiteSpace($line)) { $diskLineCount++ }
                    }
                    'diskafter' {
                        if (-not [string]::IsNullOrWhiteSpace($line)) { $diskLineCount++ }
                    }
                    'files' {
                        $trim = $line.TrimEnd([char]13)
                        if ($trim.Length -gt 0 -and $trim -ne '(なし)' -and $trim -notmatch '^=+$') {
                            $deleteFileCount++
                        }
                    }
                    'dirs' {
                        $trim = $line.TrimEnd([char]13)
                        if ($trim.Length -gt 0 -and $trim -ne '(なし)' -and $trim -notmatch '^=+$') {
                            $deleteDirCount++
                        }
                    }
                    'deleteissues' {
                        $trim = $line.Trim()
                        if ($trim.Length -gt 0 -and $trim -ne '(なし)' -and $trim -notmatch '^=+$') {
                            $deleteIssueCount++
                        }
                    }
                    default { }
                }
            }
        }
        finally {
            $reader.Dispose()
        }
    }
    if ($serviceCount -eq 0 -and $summaryServiceCount -gt 0) {
        $serviceCount = $summaryServiceCount
    }
    return [pscustomobject]@{
        Path                = $fullPath
        FileSizeBytes       = [int64]$fileInfo.Length
        TotalLines          = $totalLines
        ExecutedAt          = $executedAt
        BaseDir             = $baseDir
        ExecutionMode       = $executionMode
        ReportMaxDepth      = $reportMaxDepth
        ServiceCount        = $serviceCount
        DeleteFileCount     = $deleteFileCount
        DeleteDirCount      = $deleteDirCount
        DeleteIssueCount    = $deleteIssueCount
        CurrentLinkCount    = $currentLinkCount
        DiskLineCount       = $diskLineCount
        InventoryEntryCount = $inventoryEntryCount
        InventoryDirCount   = $inventoryDirCount
        MaxObservedDepth    = $maxObservedDepth
        DepthCountsAll      = $depthAll
        DepthCountsDirs     = $depthDirs
    }
}

function Get-FilteredTreeRowCount {
    param(
        $Preview,
        [int]$TreeMaxDepth = -1,
        [bool]$TreeDirsOnly = $false
    )
    if ($null -eq $Preview) {
        return 0
    }
    $source = $Preview.DepthCountsAll
    if ($TreeDirsOnly) {
        $source = $Preview.DepthCountsDirs
    }
    if ($null -eq $source -or $source.Count -eq 0) {
        return 0
    }
    $sum = 0
    foreach ($depth in @($source.Keys)) {
        if ($TreeMaxDepth -lt 0 -or [int]$depth -le $TreeMaxDepth) {
            $sum += [int]$source[$depth]
        }
    }
    return $sum
}

function Get-EstimatedExportDuration {
    param(
        $Preview,
        $Options
    )
    if ($null -eq $Options) {
        $Options = New-ExportOptions
    }
    $excelMaxRows = 1048000
    $totalLines = 0
    $invCount = 0
    $deleteFileCount = 0
    $deleteDirCount = 0
    $deleteIssueCount = 0
    $serviceCount = 0
    $diskLineCount = 0
    $linkCount = 0
    if ($null -ne $Preview) {
        $totalLines = [int]$Preview.TotalLines
        $invCount = [int]$Preview.InventoryEntryCount
        $deleteFileCount = [int]$Preview.DeleteFileCount
        $deleteDirCount = [int]$Preview.DeleteDirCount
        if ($Preview.PSObject.Properties['DeleteIssueCount']) {
            $deleteIssueCount = [int]$Preview.DeleteIssueCount
        }
        $serviceCount = [int]$Preview.ServiceCount
        $diskLineCount = [int]$Preview.DiskLineCount
        $linkCount = [int]$Preview.CurrentLinkCount
    }

    $skipInventory = [bool](
        $Options.SkipAnalytics -and
        (-not [bool]$Options.IncludeSheets['Tree']) -and
        (-not [bool]$Options.IncludeSheets['DeleteFiles']) -and
        (-not [bool]$Options.IncludeSheets['DeleteDirs'])
    )

    # 係数は C# 高速解析・C# 1パス集計の実測 (98k 構造 + 80k 削除で分析 0.22 秒) に合わせている。
    $parseSec = 0.3 + ($totalLines * $(if ($skipInventory) { 0.000005 } else { 0.00001 }))
    $analyticsSec = 0.0
    if (-not [bool]$Options.SkipAnalytics) {
        $analyticsSec = 0.1 + ($invCount * 0.000003) + (($deleteFileCount + $deleteDirCount) * 0.000002)
    }
    $startupSec = 3.0
    # 印刷設定は最後にまとめて反映する (PrintCommunication を止めている)
    $pageSetupPerSheet = $(if ([bool]$Options.SkipPageSetup) { 0.0 } else { 0.6 })
    $treeRowFactor = $(if ([bool]$Options.SkipConditionalFormatting) { 0.00008 } else { 0.0001 })
    $targetRowFactor = $(if ([bool]$Options.SkipConditionalFormatting) { 0.00005 } else { 0.00007 })

    $treeRowCount = Get-FilteredTreeRowCount -Preview $Preview -TreeMaxDepth ([int]$Options.TreeMaxDepth) -TreeDirsOnly ([bool]$Options.TreeDirsOnly)
    $sheetEstimates = [ordered]@{}
    $enabledSheetCount = 0
    $totalWrittenRows = 0
    $sheetsTotalSec = 0.0
    $blockedReasons = New-Object System.Collections.Generic.List[string]

    foreach ($def in (Get-ExportSheetCatalog)) {
        $enabled = [bool]$Options.IncludeSheets[$def.Key]
        $rows = 0
        $baseSec = 0.35
        $rowSec = 0.0
        switch ($def.Key) {
            'Overview' { $rows = 45; $baseSec = 2.5 }
            'Analysis' { $rows = 70; $baseSec = 2.5 }
            'Services' { $rows = [Math]::Max(1, $serviceCount + 1); $baseSec = 1.0 }
            'Tree' { $rows = $treeRowCount; $baseSec = 0.6; $rowSec = $rows * $treeRowFactor }
            'Disk' { $rows = [Math]::Max(1, $diskLineCount); $baseSec = 0.4; $rowSec = $rows * 0.0005 }
            'DeleteFiles' { $rows = $deleteFileCount; $baseSec = 0.5; $rowSec = $rows * $targetRowFactor }
            'DeleteDirs' { $rows = $deleteDirCount; $baseSec = 0.5; $rowSec = $rows * $targetRowFactor }
            'CurrentLinks' { $rows = $linkCount; $baseSec = 0.4; $rowSec = $rows * 0.0005 }
            'Result' { $rows = 12 + $deleteIssueCount; $baseSec = 0.5; $rowSec = $deleteIssueCount * $targetRowFactor }
        }
        $exceeds = $false
        $sec = 0.0
        if ($enabled) {
            $enabledSheetCount++
            $totalWrittenRows += $rows
            $sec = $baseSec + $pageSetupPerSheet + $rowSec
            $sheetsTotalSec += $sec
            if ($rows -gt $excelMaxRows) {
                $exceeds = $true
                [void]$blockedReasons.Add("$($def.Name) ($($rows.ToString('#,##0')) 行) が Excel の上限 ($($excelMaxRows.ToString('#,##0')) 行) を超えています。")
            }
        }
        $sheetEstimates[$def.Key] = [pscustomobject]@{
            Key               = $def.Key
            Name              = $def.Name
            Enabled           = $enabled
            RowCount          = $rows
            Seconds           = $sec
            FormattedSeconds  = $(if ($enabled) { Format-DurationJa -Seconds $sec -AllowSubSecond } else { 'スキップ' })
            ExceedsExcelLimit = $exceeds
        }
    }

    if ($enabledSheetCount -eq 0) {
        [void]$blockedReasons.Add('出力するシートを1つ以上選択してください。')
    }

    $saveSec = 0.6 + ($totalWrittenRows * 0.000008)
    $totalSec = $parseSec + $analyticsSec + $startupSec + $sheetsTotalSec + $saveSec
    if ($enabledSheetCount -eq 0) {
        $totalSec = 0.0
    }
    if (-not $script:ReportFastCompiled -and $enabledSheetCount -gt 0) {
        # 補助クラスを使えない環境では、解析・集計・行生成の PowerShell 処理分だけ大きく増える
        $parseSec = $parseSec * 5.0
        $analyticsSec = $analyticsSec * 12.0
        $totalSec = $parseSec + $analyticsSec + $startupSec + ($sheetsTotalSec * 2.0) + $saveSec
    }

    $severity = 'Normal'
    $recommendation = '通常の処理時間です。このまま「Excel作成開始」を実行できます。'
    $treeHeavy = ($sheetEstimates['Tree'].Enabled -and $treeRowCount -ge 500000)
    $treeLarge = ($sheetEstimates['Tree'].Enabled -and $treeRowCount -ge 100000)
    if ($blockedReasons.Count -gt 0) {
        $severity = 'Blocked'
        $recommendation = ($blockedReasons -join ' ')
    }
    elseif ($totalSec -ge 180.0 -or $treeHeavy) {
        $severity = 'Heavy'
        $tips = New-Object System.Collections.Generic.List[string]
        if ($sheetEstimates['Tree'].Enabled -and $treeRowCount -ge 50000) {
            [void]$tips.Add('「ディレクトリ構造の出力をスキップ」または最大深さの制限')
        }
        if ($sheetEstimates['DeleteFiles'].Enabled -and $deleteFileCount -ge 200000) {
            [void]$tips.Add('「削除対象一覧の出力をスキップ」')
        }
        if (-not [bool]$Options.SkipAnalytics -and $invCount -ge 300000) {
            [void]$tips.Add('「詳細分析の集計をスキップ」')
        }
        if (-not [bool]$Options.SkipPageSetup) {
            [void]$tips.Add('「印刷設定をスキップ」')
        }
        if ($tips.Count -eq 0) {
            [void]$tips.Add('軽量または最速プリセットの利用')
        }
        $recommendation = '処理が非常に長くなるか、できたブックが Excel で重くなる見込みです。' + ($tips -join '、') + 'を推奨します。'
    }
    elseif ($totalSec -ge 60.0 -or $treeLarge) {
        $severity = 'Warning'
        $tips = New-Object System.Collections.Generic.List[string]
        if ($sheetEstimates['Tree'].Enabled -and $treeRowCount -ge 50000) {
            [void]$tips.Add('最大深さの制限やディレクトリ構造のスキップ')
        }
        if (-not [bool]$Options.SkipPageSetup) {
            [void]$tips.Add('印刷設定のスキップ')
        }
        if ($tips.Count -eq 0) {
            [void]$tips.Add('不要シートの除外')
        }
        $recommendation = 'やや時間がかかる見込みです。短縮したい場合は ' + ($tips -join '・') + 'をご検討ください。'
        if ($treeLarge) {
            $recommendation += '構造の行が多いため、できたブックを Excel で開くときも重くなります。'
        }
    }

    return [pscustomobject]@{
        TotalSeconds      = $totalSec
        FormattedDuration = $(if ($enabledSheetCount -eq 0) { '-' } else { Format-DurationJa -Seconds $totalSec })
        ParseSeconds      = $parseSec
        AnalyticsSeconds  = $analyticsSec
        StartupSeconds    = $startupSec
        SaveSeconds       = $saveSec
        SheetEstimates    = $sheetEstimates
        EnabledSheetCount = $enabledSheetCount
        TotalWrittenRows  = $totalWrittenRows
        TreeRowCount      = $treeRowCount
        SkipInventory     = $skipInventory
        Severity          = $severity
        Recommendation    = $recommendation
    }
}

function ConvertFrom-CleanupReportText {
    param(
        [string]$Text,
        # 指定するとファイルを 1 行ずつ読む (大きなレポートでも全体を配列にしない)
        [string]$Path,
        [switch]$ShowProgress,
        [switch]$SkipAnalytics,
        [switch]$SkipInventoryEntries,
        $ProgressState = $null,
        [int]$ProgressStartPercent = 0,
        [int]$ProgressEndPercent = 15,
        [ref]$InventoryIndex
    )
    Set-StrictMode -Version 2.0
    $report = New-CleanupReport
    $fast = $script:ReportFast
    $section = 'preamble'
    $inInventory = $false
    $inventorySeen = $false
    $inventoryClosed = $false
    $lastLabel = ''
    $lineNo = 0
    $entryLines = 0
    $badEntryColumns = 0
    $badEntryNumbers = 0
    $tab = [char]9
    $reportProgress = ($ShowProgress -or $null -ne $ProgressState)
    $parseEnd = $ProgressEndPercent
    if (-not $SkipAnalytics -and $ProgressEndPercent -gt ($ProgressStartPercent + 2)) {
        $parseEnd = $ProgressStartPercent + [int][Math]::Floor(($ProgressEndPercent - $ProgressStartPercent) * 0.65)
    }

    # ReadLine は CRLF・LF・単独の CR をどれも改行として扱う (従来の正規化と同じ)
    $stream = $null
    $totalUnits = [int64]0
    $sizeText = ''
    if (-not [string]::IsNullOrEmpty($Path)) {
        $utf8 = New-Object System.Text.UTF8Encoding $false
        $reader = New-Object System.IO.StreamReader ((Resolve-ReportFilePath $Path), $utf8, $true, 65536)
        $stream = $reader.BaseStream
        $totalUnits = [int64]$stream.Length
        $sizeText = Format-ByteSize $totalUnits
    }
    else {
        if ($null -eq $Text) {
            $Text = ''
        }
        if ($Text.Length -gt 0 -and $Text[0] -eq [char]0xFEFF) {
            $Text = $Text.Substring(1)
        }
        $reader = New-Object System.IO.StringReader ($Text)
        $totalUnits = [int64]$Text.Length
        $sizeText = ('{0} 文字' -f $Text.Length.ToString('#,##0'))
    }
    $consumed = [int64]0
    if ($reportProgress) {
        Write-ConvertProgress -Message ('レポートを解析しています... ({0})' -f $sizeText) -Percent $ProgressStartPercent -ProgressState $ProgressState
    }
    try {
        while ($null -ne ($line = $reader.ReadLine())) {
            $lineNo++
            if ($null -eq $stream) {
                $consumed += $line.Length + 1
            }
            if (($lineNo % 4096) -eq 0) {
                Assert-NotCancelled -ProgressState $ProgressState
                if ($reportProgress -and ($lineNo % 32768) -eq 0) {
                    $done = $consumed
                    if ($null -ne $stream) {
                        $done = [int64]$stream.Position
                    }
                    $ratio = [Math]::Min(1.0, [double]$done / [double][Math]::Max([int64]1, $totalUnits))
                    $pct = $ProgressStartPercent + [int][Math]::Floor(($parseEnd - $ProgressStartPercent) * $ratio)
                    Write-ConvertProgress -Message ('レポート解析中: {0} 行 ({1}%)' -f $lineNo.ToString('#,##0'), [int](100 * $ratio)) -Percent $pct -ProgressState $ProgressState
                }
            }
            if ($inInventory) {
                # 構造行 (E) が大半を占める。1 行ごとの関数呼び出しを避ける
                if ($line.Length -gt 1 -and $line[0] -ceq 'E' -and $line[1] -eq $tab) {
                    $entryLines++
                    if ($SkipInventoryEntries) {
                        $lastTab = $line.LastIndexOf($tab)
                        if ($lastTab -lt 0 -or $line.Substring($lastTab + 1) -ne '0') {
                            continue
                        }
                    }
                    $status = $fast::AddEntryLine($line, $report.InventoryEntries)
                    if ($status -eq 1) {
                        $badEntryColumns++
                    }
                    elseif ($status -eq 2) {
                        $badEntryNumbers++
                    }
                    continue
                }
                if ($line -ceq 'INVENTORY_TSV_END') {
                    $inInventory = $false
                    $inventoryClosed = $true
                    continue
                }
                if ($line.Length -gt 0 -and $line[0] -ne '#' -and -not [string]::IsNullOrWhiteSpace($line)) {
                    Add-InventoryRecord -Report $report -Line $line
                }
                continue
            }
            if ($line -ceq 'INVENTORY_TSV_BEGIN') {
                $inInventory = $true
                $inventorySeen = $true
                continue
            }
            if ($line.Length -gt 2 -and $line[0] -eq '[' -and $line -match '^\[(.+)\]\s*$') {
                $section = Get-ReportSectionName $Matches[1]
                continue
            }
            switch ($section) {
                'files' {
                    # パス末尾の空白は名前の一部になり得るため削らない。TSV 規則のエスケープを戻す
                    if ($line.Length -gt 0 -and $line -cne '(なし)' -and $line.TrimStart('=').Length -gt 0) {
                        if ($line.IndexOf('\') -ge 0) {
                            [void]$report.DeleteFiles.Add($fast::UnescapeTsv($line))
                        }
                        else {
                            [void]$report.DeleteFiles.Add($line)
                        }
                    }
                }
                'dirs' {
                    if ($line.Length -gt 0 -and $line -cne '(なし)' -and $line.TrimStart('=').Length -gt 0) {
                        if ($line.IndexOf('\') -ge 0) {
                            [void]$report.DeleteDirs.Add($fast::UnescapeTsv($line))
                        }
                        else {
                            [void]$report.DeleteDirs.Add($line)
                        }
                    }
                }
                'preamble' { Add-PreambleLine -Report $report -Line $line -LastLabel ([ref]$lastLabel) }
                'current' { Add-CurrentLinkLine -Report $report -Line $line }
                'intermediatelinks' { Add-IntermediateLinkLine -Report $report -Line $line }
                'services' { Add-ServiceSummaryLine -Report $report -Line $line }
                'diskbefore' { if (-not [string]::IsNullOrWhiteSpace($line)) { [void]$report.DiskBefore.Add($line) } }
                'diskafter' { if (-not [string]::IsNullOrWhiteSpace($line)) { [void]$report.DiskAfter.Add($line) } }
                'result' { Add-DeletionResultLine -Report $report -Line $line }
                'scandetails' { Add-ScanDetailLine -Report $report -Line $line }
                'protection' { Add-ProtectionNoteLine -Report $report -Line $line }
                'deleteissues' { Add-DeleteIssueLine -Report $report -Line $line }
                default { }
            }
        }
    }
    finally {
        $reader.Dispose()
    }
    Assert-NotCancelled -ProgressState $ProgressState
    if ($badEntryColumns -gt 0) {
        [void]$report.ParseNotes.Add("構造行のうち $badEntryColumns 行は列数が不足しているため読み飛ばしました。")
    }
    if ($badEntryNumbers -gt 0) {
        [void]$report.ParseNotes.Add("構造行のうち $badEntryNumbers 行はサイズや深さの数値を読めないため読み飛ばしました。")
    }
    # 転送が途中で止まったテキストを、そのまま正しい集計として扱わない
    if (-not $inventorySeen -and $report.Headers.Contains('削除対象ファイル総数')) {
        [void]$report.ParseNotes.Add('構造一覧 (INVENTORY_TSV) がありません。古い形式のレポートか、転送が途中で切れている可能性があります。サイズに基づく分析はできません。')
    }
    elseif ($inventorySeen -and -not $inventoryClosed) {
        [void]$report.ParseNotes.Add('レポートが途中で切れている可能性があります (INVENTORY_TSV_END がありません)。転送が完了しているか確認し、必要ならテキストを取り直してください。')
    }
    elseif ($report.InventoryHeaders.ContainsKey('entry_count')) {
        $declaredEntries = ConvertTo-Int64OrNull $report.InventoryHeaders['entry_count']
        if ($null -ne $declaredEntries -and [int64]$declaredEntries -ne [int64]$entryLines) {
            [void]$report.ParseNotes.Add("構造行の件数がレポートの記載 ($declaredEntries 件) と一致しません (読み取り $entryLines 件)。レポートが壊れているか、途中で切れている可能性があります。")
        }
    }
    $depthLimit = Get-InventoryDepthLimit $report
    if ($null -ne $depthLimit) {
        [void]$report.ParseNotes.Add("構造一覧の行は深さ $depthLimit までです。ディレクトリサイズは配下のファイルとシンボリックリンクの見かけサイズの合計ですが、構造に基づく件数、削除見込のサイズ、保持の内訳、ファイルの上位・年齢の分析は、深さ $depthLimit までの行だけが対象です。削除対象一覧は深さ制限されていません。")
    }
    Add-CleanupWarnings -Report $report
    # 分析と削除対象シートで同じパス索引を使う。単独解析ではレポートに索引を保持しない。
    $index = $null
    if ($null -ne $InventoryIndex) {
        $index = Get-InventoryIndex $report
        $InventoryIndex.Value = $index
    }
    if ($SkipAnalytics) {
        if ($ShowProgress -or $null -ne $ProgressState) {
            Write-ConvertProgress -Message '解析完了（詳細分析はスキップ設定のため省略しました）。' -Percent $ProgressEndPercent -ProgressState $ProgressState
        }
        return $report
    }
    if ($ShowProgress -or $null -ne $ProgressState) {
        Write-ConvertProgress -Message '解析完了。集計・分析を行っています...' -Percent $parseEnd -ProgressState $ProgressState
    }
    $report.Analytics = Get-CleanupAnalytics -Report $report -InventoryIndex $index
    Assert-NotCancelled -ProgressState $ProgressState
    $warningList = New-Object System.Collections.Generic.List[string]
    foreach ($warning in @($report.Warnings)) {
        [void]$warningList.Add([string]$warning)
    }
    foreach ($row in $report.Analytics.Consistency) {
        if (-not $row.Ok) {
            $reportedText = '記載なし'
            if ($null -ne $row.Reported) {
                $reportedText = [string]$row.Reported
            }
            [void]$warningList.Add("件数の不一致: $($row.Name) はレポートが $reportedText 、一覧が $($row.Actual) です。")
        }
    }
    # 概要が同じ品質注記で埋まらないよう、種類ごとの件数で要約する (全パスは分析シートに残す)
    $qCounts = [ordered]@{
        '重複'                 = 0
        'サービス行と構造行の不一致' = 0
        '削除一覧と集計の不一致'    = 0
        '保護先との矛盾'          = 0
        'ベース外・未対応の保護先'  = 0
        'その他'                = 0
    }
    foreach ($note in $report.Analytics.QualityNotes) {
        $nt = [string]$note
        if ($nt -match '重複しています') {
            $qCounts['重複']++
        }
        elseif ($nt -match '構造一覧にありません|同じパスの構造行は|と、構造行（') {
            $qCounts['サービス行と構造行の不一致']++
        }
        elseif ($nt -match '削除対象ファイルは集計が') {
            $qCounts['削除一覧と集計の不一致']++
        }
        elseif ($nt -match '削除条件と矛盾します') {
            $qCounts['保護先との矛盾']++
        }
        elseif ($nt -match '保護先を構造一覧のパスへ対応できませんでした') {
            $qCounts['ベース外・未対応の保護先']++
        }
        else {
            $qCounts['その他']++
        }
    }
    foreach ($cat in @($qCounts.Keys)) {
        if ([int]$qCounts[$cat] -gt 0) {
            [void]$warningList.Add("データ品質（$cat）: $($qCounts[$cat]) 件。パスは分析シートの「データ品質」を参照してください。")
        }
    }
    $report.Warnings = @($warningList)
    $report.Analytics.Findings = @(New-CleanupFindings -Report $report -Analytics $report.Analytics)
    if ($ShowProgress -or $null -ne $ProgressState) {
        Write-ConvertProgress -Message '集計・分析が完了しました。' -Percent $ProgressEndPercent -ProgressState $ProgressState
    }
    return $report
}

function Get-InventoryIndex {
    param($Report)
    # パスは大文字と小文字を区別する (Error.log と error.log は別のファイル)
    $built = $script:ReportFast::BuildInventoryIndex($Report.InventoryEntries)
    if ($null -ne $built) {
        return , $built
    }
    return , ([CleanupReportFastPs]::BuildInventoryIndex($Report.InventoryEntries))
}

# レポートのベースディレクトリ (論理パスと実パス)。current のリンク先は実パスで記録される
function Get-ReportBaseDirs {
    param($Report)
    $logical = ''
    if ($Report.InventoryHeaders.ContainsKey('base_dir')) {
        $logical = [string]$Report.InventoryHeaders['base_dir']
    }
    elseif ($Report.Headers.Contains('対象ベースディレクトリ')) {
        $logical = ([string]$Report.Headers['対象ベースディレクトリ']).Trim()
    }
    $real = ''
    if ($Report.InventoryHeaders.ContainsKey('base_dir_real')) {
        $real = [string]$Report.InventoryHeaders['base_dir_real']
    }
    elseif ($Report.Headers.Contains('ベースの実パス')) {
        $real = ([string]$Report.Headers['ベースの実パス']).Trim()
    }
    return [pscustomobject]@{ Logical = $logical; Real = $real }
}

# ベースがシンボリックリンクのとき、実パスで書かれたパスを構造一覧と同じ論理パスへ直す
function ConvertTo-LogicalReportPath {
    param([string]$Path, [string]$BaseReal, [string]$BaseLogical)
    if ([string]::IsNullOrEmpty($Path) -or [string]::IsNullOrEmpty($BaseReal) -or [string]::IsNullOrEmpty($BaseLogical)) {
        return $Path
    }
    $realTrim = $BaseReal.TrimEnd('/')
    $logicalTrim = $BaseLogical.TrimEnd('/')
    if ($realTrim.Length -eq 0 -or $realTrim -ceq $logicalTrim) {
        return $Path
    }
    if ($Path -ceq $realTrim) {
        if ($logicalTrim.Length -eq 0) {
            return '/'
        }
        return $logicalTrim
    }
    if ($Path.StartsWith($realTrim + '/', [System.StringComparison]::Ordinal)) {
        return $logicalTrim + $Path.Substring($realTrim.Length)
    }
    return $Path
}

function Get-SnapshotBytes {
    param($Report)
    # 深さ 0 の構造行が無いときはサービス合計で代用しない (サービス外ファイルの欠落や途中切れを隠さない)
    $total = $null
    foreach ($entry in $Report.InventoryEntries) {
        if ($entry.Depth -eq 0) {
            if ($null -eq $total) {
                $total = [int64]0
            }
            $total += [int64]$entry.AggBytes
        }
    }
    return $total
}

function Get-MergedServiceRows {
    param($Report)
    $summaryByPath = New-OrdinalMap
    $orderedSummary = New-Object System.Collections.Generic.List[object]
    foreach ($summary in $Report.ServiceSummaries) {
        if ($summary.IsTotal) {
            continue
        }
        $summaryByPath[$summary.Path] = $summary
        [void]$orderedSummary.Add($summary)
    }
    $rows = New-Object System.Collections.Generic.List[object]
    if ($Report.InventoryServices.Count -gt 0) {
        foreach ($inv in $Report.InventoryServices) {
            $summary = $null
            if ($summaryByPath.ContainsKey($inv.Path)) {
                $summary = $summaryByPath[$inv.Path]
            }
            [void]$rows.Add([pscustomobject]@{ Inventory = $inv; Summary = $summary })
        }
        return , $rows
    }
    foreach ($summary in $orderedSummary) {
        [void]$rows.Add([pscustomobject]@{ Inventory = $null; Summary = $summary })
    }
    return , $rows
}

function Get-ColumnLetter {
    param([int]$Index)
    $number = $Index
    $name = ''
    while ($number -gt 0) {
        $remainder = ($number - 1) % 26
        $name = [char](65 + $remainder) + $name
        $number = [int](($number - 1) / 26)
    }
    return $name
}

function Set-RangeFont {
    param(
        $Range,
        [int]$Size,
        [int]$Color,
        [bool]$Bold,
        [bool]$Italic = $false
    )
    $Range.Font.Name = $script:FontName
    $Range.Font.Size = $Size
    $Range.Font.Color = $Color
    $Range.Font.Bold = $Bold
    $Range.Font.Italic = $Italic
}

function Set-ThinBorder {
    param($Range, [int]$Color)
    $Range.Borders.LineStyle = 1
    $Range.Borders.Weight = 2
    $Range.Borders.Color = $Color
}

function Write-CellMatrixCellByCell {
    param(
        $Sheet,
        [int]$StartRow,
        [int]$StartColumn,
        $Matrix,
        [int]$RowOffset,
        [int]$RowLength,
        [int]$ColumnCount
    )
    for ($r = 0; $r -lt $RowLength; $r++) {
        $srcRow = $RowOffset + $r
        for ($column = 0; $column -lt $ColumnCount; $column++) {
            $value = $Matrix[$srcRow, $column]
            $cell = $Sheet.Cells.Item(($StartRow + $srcRow), ($StartColumn + $column))
            if ($null -eq $value -or ($value -is [string] -and [string]$value -eq '')) {
                $cell.Value2 = ''
            }
            elseif ($value -is [string]) {
                $strVal = [string]$value
                if ($strVal.Length -gt 32767) {
                    $strVal = $strVal.Substring(0, 32750) + '... (truncated)'
                }
                $cell.Value2 = $strVal
            }
            else {
                $number = [double]$value
                $rounded = [math]::Round($number)
                if ([math]::Abs($number - $rounded) -lt 0.000001) {
                    $literal = ([int64]$rounded).ToString([System.Globalization.CultureInfo]::InvariantCulture)
                }
                else {
                    $literal = $number.ToString('G15', [System.Globalization.CultureInfo]::InvariantCulture)
                }
                $cell.Formula = $literal
            }
        }
    }
}

function Write-CellMatrix {
    param(
        $Sheet,
        [int]$StartRow,
        [int]$StartColumn,
        $Matrix,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null
    )
    $rowCount = $Matrix.GetLength(0)
    $columnCount = $Matrix.GetLength(1)
    if ($rowCount -le 0 -or $columnCount -le 0) {
        return
    }
    $chunkSize = Get-ChunkRowCount -Columns $columnCount
    for ($offset = 0; $offset -lt $rowCount; $offset += $chunkSize) {
        Assert-NotCancelled -ProgressState $ProgressState
        $len = [Math]::Min($chunkSize, $rowCount - $offset)
        $chunk = New-Object 'object[,]' $len, $columnCount
        for ($r = 0; $r -lt $len; $r++) {
            $srcRow = $offset + $r
            for ($column = 0; $column -lt $columnCount; $column++) {
                $value = $Matrix[$srcRow, $column]
                if ($null -eq $value -or ($value -is [string] -and [string]$value -eq '')) {
                    $chunk[$r, $column] = ''
                }
                elseif ($value -is [string]) {
                    $chunk[$r, $column] = [string]$value
                }
                else {
                    $chunk[$r, $column] = [double]$value
                }
            }
        }
        $firstRow = $StartRow + $offset
        $lastRow = $firstRow + $len - 1
        try {
            $targetRange = $Sheet.Range($Sheet.Cells.Item($firstRow, $StartColumn), $Sheet.Cells.Item($lastRow, $StartColumn + $columnCount - 1))
            # [object[,]] で PSObject の包みを外して渡す。Windows PowerShell 5.1 の COM バインダーは、
            # 先に関数の戻り値 (PSObject で包まれた文字列) を Value2 へ入れると、その後の「包まれた値」を
            # 文字列へ変換しようとして InvalidCastException になる。そうなると 1 セルずつの書き込みに
            # 切り替わり、大きな表では何十分もかかっていた。
            $targetRange.Value2 = [object[,]]$chunk
        }
        catch {
            # COM 配列代入が失敗する環境・長大文字列ではセル単位のフォールバックへ切り替える。
            # 遅くなるので、起きたことを最後に進捗ログへ書く
            Register-CellWriteFallback -Message $_.Exception.Message
            Write-CellMatrixCellByCell -Sheet $Sheet -StartRow $StartRow -StartColumn $StartColumn `
                -Matrix $Matrix -RowOffset $offset -RowLength $len -ColumnCount $columnCount
        }
        if ($null -ne $ProgressCallback) {
            & $ProgressCallback ($offset + $len) $rowCount
        }
    }
}

# 1 回の COM 呼び出しで渡す行数。セル数で約 2 万になるようにする (COM の往復回数を減らす)
function Get-ChunkRowCount {
    param([int]$Columns)
    if ($Columns -le 0) {
        return 2000
    }
    return [int][Math]::Max(200, [Math]::Min(5000, [Math]::Floor(20000 / $Columns)))
}

# 2 次元配列の先頭 Rows 行を、指定行から書く。足りない行は配列の末尾を使わない。
function Write-SheetChunk {
    param(
        $Sheet,
        [int]$StartRow,
        $Chunk,
        [int]$Rows,
        [int]$Columns
    )
    if ($Rows -le 0) {
        return
    }
    $data = $Chunk
    if ($Rows -lt $Chunk.GetLength(0)) {
        $data = New-Object 'object[,]' $Rows, $Columns
        # 2 次元配列は行優先で並ぶので、先頭から Rows*Columns 要素を写せばよい
        [Array]::Copy($Chunk, $data, $Rows * $Columns)
    }
    try {
        $target = $Sheet.Range($Sheet.Cells.Item($StartRow, 1), $Sheet.Cells.Item($StartRow + $Rows - 1, $Columns))
        # PSObject の包みを外す (Write-CellMatrix の説明を参照)
        $target.Value2 = [object[,]]$data
    }
    catch {
        # COM 配列代入が失敗する環境・長大文字列ではセル単位のフォールバックへ切り替える
        Register-CellWriteFallback -Message $_.Exception.Message
        Write-CellMatrixCellByCell -Sheet $Sheet -StartRow ($StartRow) -StartColumn 1 -Matrix $data -RowOffset 0 -RowLength $Rows -ColumnCount $Columns
    }
}

# 一括書き込みの失敗 (1 セルずつに切り替えた回数と最初の理由)
$script:CellWriteFallbackCount = 0
$script:CellWriteFallbackMessage = ''
function Register-CellWriteFallback {
    param([string]$Message)
    $script:CellWriteFallbackCount++
    if ([string]::IsNullOrEmpty($script:CellWriteFallbackMessage)) {
        $script:CellWriteFallbackMessage = $Message
    }
}

# 列ごとの表示形式。文字列の列は書き込む前に文字列形式 (@) にしておく。
# 一般形式のまま書くと、Excel が「2026-11-27 01:00:00」を日時に、「20.0%」を 0.2 に、
# 「00123」を 123 に変えてしまう。日時の列は年月日と時刻を秒まで表示する。
function Set-ColumnFormats {
    param(
        $Sheet,
        [int]$FirstRow,
        [int]$LastRow,
        [int]$ColumnCount,
        [int[]]$NumericColumns = @(),
        [int[]]$DateColumns = @()
    )
    if ($LastRow -lt $FirstRow -or $ColumnCount -le 0) {
        return
    }
    for ($column = 1; $column -le $ColumnCount; $column++) {
        $range = $Sheet.Range($Sheet.Cells.Item($FirstRow, $column), $Sheet.Cells.Item($LastRow, $column))
        if (@($DateColumns) -contains $column) {
            $range.NumberFormat = $script:ExcelDateTimeFormat
        }
        elseif (@($NumericColumns) -contains $column) {
            $range.NumberFormat = '#,##0'
        }
        else {
            $range.NumberFormat = '@'
        }
    }
}

# 注意すべき行の文字色を、連続する行ごとにまとめて設定する (1 セルずつ COM を呼ばない)
function Set-CautionRuns {
    param(
        $Sheet,
        [int]$Column,
        [int]$FirstDataRow,
        $Flags
    )
    if ($Column -le 0 -or $null -eq $Flags) {
        return
    }
    $count = @($Flags).Count
    $row = 0
    while ($row -lt $count) {
        if (-not $Flags[$row]) {
            $row++
            continue
        }
        $start = $row
        while ($row -lt $count -and $Flags[$row]) {
            $row++
        }
        $range = $Sheet.Range($Sheet.Cells.Item($FirstDataRow + $start, $Column), $Sheet.Cells.Item($FirstDataRow + $row - 1, $Column))
        $range.Font.Name = $script:FontName
        $range.Font.Color = $script:ColorWarn
        $range.Font.Bold = $true
    }
}

function New-CellMatrix {
    param(
        [System.Collections.Generic.List[object]]$Rows,
        [int]$Columns
    )
    $matrix = New-Object 'object[,]' $Rows.Count, $Columns
    for ($row = 0; $row -lt $Rows.Count; $row++) {
        $source = @($Rows[$row])
        for ($column = 0; $column -lt $Columns; $column++) {
            $value = ''
            if ($column -lt $source.Count -and $null -ne $source[$column]) {
                $value = $source[$column]
            }
            $matrix[$row, $column] = $value
        }
    }
    # 2次元配列をパイプラインで展開しない
    return ,$matrix
}

function Set-SheetChrome {
    param(
        $Excel,
        $Sheet,
        [string]$HeaderTitle,
        [int]$HeaderRows,
        [int]$TabColor,
        [bool]$SkipPageSetup = $false
    )
    $Sheet.Tab.Color = $TabColor
    $Sheet.Activate() | Out-Null
    $window = $Excel.ActiveWindow
    if ($null -ne $window) {
        $window.FreezePanes = $false
        if ($HeaderRows -gt 0) {
            $window.SplitColumn = 0
            $window.SplitRow = $HeaderRows
            $window.FreezePanes = $true
        }
        $window.DisplayGridlines = $false
        $window.Zoom = 100
    }

    if ($SkipPageSetup) {
        return
    }

    $page = $Sheet.PageSetup
    $page.Orientation = 2
    $page.PaperSize = 9
    $page.Zoom = $false
    $page.FitToPagesWide = 1
    try {
        $page.FitToPagesTall = $false
    }
    catch {
        $page.FitToPagesTall = 0
    }
    $page.CenterHorizontally = $true
    $page.PrintGridlines = $false
    $page.PrintHeadings = $false
    $page.LeftMargin = $Excel.CentimetersToPoints(1.2)
    $page.RightMargin = $Excel.CentimetersToPoints(1.2)
    $page.TopMargin = $Excel.CentimetersToPoints(1.5)
    $page.BottomMargin = $Excel.CentimetersToPoints(1.4)
    $page.HeaderMargin = $Excel.CentimetersToPoints(0.6)
    $page.FooterMargin = $Excel.CentimetersToPoints(0.6)
    if ($HeaderRows -gt 0) {
        $page.PrintTitleRows = '$1:$' + $HeaderRows
    }
    $page.LeftHeader = '&"' + $script:FontName + '"&8' + $HeaderTitle
    $page.RightHeader = '&"' + $script:FontName + '"&8&D'
    $page.LeftFooter = '&"' + $script:FontName + '"&8ログクリーンアップ レポート'
    $page.RightFooter = '&"' + $script:FontName + '"&8&P / &N'
    $page.CenterFooter = ''
}

function Set-PreferredWidths {
    param(
        $Sheet,
        [int]$ColumnCount,
        [hashtable]$Preferred
    )
    for ($column = 1; $column -le $ColumnCount; $column++) {
        $item = $Sheet.Columns.Item($column)
        if ($Preferred.ContainsKey($column)) {
            $item.ColumnWidth = $Preferred[$column]
        }
        else {
            $item.AutoFit() | Out-Null
            if ($item.ColumnWidth -lt 12) {
                $item.ColumnWidth = 12
            }
            if ($item.ColumnWidth -gt 70) {
                $item.ColumnWidth = 70
            }
        }
    }
}

function Add-MonotoneFormats {
    param(
        $Excel,
        $Range,
        [int]$KindColumn,
        [int]$FirstDataRow
    )
    if ($null -eq $Range -or $KindColumn -le 0) {
        return
    }
    $letter = Get-ColumnLetter $KindColumn
    $separator = ','
    try {
        $separator = [string]$Excel.International(5)
    }
    catch {
        $separator = ','
    }
    if ([string]::IsNullOrEmpty($separator)) {
        $separator = ','
    }
    $missing = [System.Reflection.Missing]::Value
    try {
        $directoryRule = $Range.FormatConditions.Add(2, $missing, ('=${0}{1}="ディレクトリ"' -f $letter, $FirstDataRow))
        $directoryRule.Interior.Pattern = 1
        $directoryRule.Interior.Color = $script:ColorDir
        $directoryRule.Font.Name = $script:FontName
        $directoryRule.Font.Color = $script:ColorText
        $directoryRule.Font.Bold = $true
        $directoryRule.StopIfTrue = $true
    }
    catch {
        return
    }
    try {
        $altFormula = '=AND(${0}{1}<>"ディレクトリ"{2}MOD(ROW(){2}2)=0)' -f $letter, $FirstDataRow, $separator
        $altRule = $Range.FormatConditions.Add(2, $missing, $altFormula)
        $altRule.Interior.Pattern = 1
        $altRule.Interior.Color = $script:ColorAlt
        $altRule.Font.Name = $script:FontName
        $altRule.Font.Color = $script:ColorText
    }
    catch {
        # ロケールで関数名を解釈できない場合でも、直接指定した文字色と警告色は残す。
    }
    try {
        $linkRule = $Range.FormatConditions.Add(2, $missing, ('=${0}{1}="シンボリックリンク"' -f $letter, $FirstDataRow))
        $linkRule.Font.Name = $script:FontName
        $linkRule.Font.Color = $script:ColorText
        $linkRule.Font.Italic = $true
    }
    catch {
    }
}

# 表形式シートの見出し行 (1 行目)
function Initialize-DataTableHeader {
    param(
        $Sheet,
        [string[]]$Headers,
        $ProgressState = $null
    )
    $columnCount = $Headers.Count
    $Sheet.Cells.Font.Name = $script:FontName
    $Sheet.Cells.Font.Size = 10
    $Sheet.Cells.Font.Color = $script:ColorText

    $headerMatrix = New-Object 'object[,]' 1, $columnCount
    for ($column = 0; $column -lt $columnCount; $column++) {
        $headerMatrix[0, $column] = $Headers[$column]
    }
    Write-CellMatrix -Sheet $Sheet -StartRow 1 -StartColumn 1 -Matrix $headerMatrix -ProgressState $ProgressState
    $headerRange = $Sheet.Range($Sheet.Cells.Item(1, 1), $Sheet.Cells.Item(1, $columnCount))
    $headerRange.Interior.Color = $script:ColorAccent
    Set-RangeFont -Range $headerRange -Size 10 -Color $script:ColorWhite -Bold $true
    $headerRange.HorizontalAlignment = -4108
    $headerRange.VerticalAlignment = -4108
    $headerRange.WrapText = $true
    Set-ThinBorder -Range $headerRange -Color $script:ColorAccent
    $Sheet.Rows.Item(1).RowHeight = 24
}

# 列幅を決めた後に見出し行の高さを内容に合わせる (折り返した見出しが切れないように)
function Update-HeaderRowHeight {
    param($Sheet, [double]$MinHeight = 24)
    try {
        $row = $Sheet.Rows.Item(1)
        [void]$row.AutoFit()
        if ([double]$row.RowHeight -lt $MinHeight) {
            $row.RowHeight = $MinHeight
        }
    }
    catch {
    }
}

# データが 0 行のときの 1 行の説明
function Write-DataTableEmpty {
    param($Sheet, [int]$ColumnCount, [string]$EmptyText)
    $Sheet.Cells.Item(2, 1).NumberFormat = '@'
    $Sheet.Cells.Item(2, 1).Value2 = ConvertTo-ExcelText $EmptyText
    $emptyRange = $Sheet.Range($Sheet.Cells.Item(2, 1), $Sheet.Cells.Item(2, $ColumnCount))
    $emptyRange.Merge() | Out-Null
    Set-RangeFont -Range $emptyRange -Size 10 -Color $script:ColorText -Bold $false -Italic $true
    $emptyRange.Interior.Color = $script:ColorAlt
    $emptyRange.VerticalAlignment = -4108
    Set-ThinBorder -Range $emptyRange -Color $script:ColorLine
    $Sheet.Rows.Item(2).RowHeight = 20
}

# データ行を書いた後の書式 (罫線、数値の右寄せ、注意の色、条件付き書式、オートフィルタ)
function Complete-DataTableBody {
    param(
        $Excel,
        $Sheet,
        [int]$ColumnCount,
        [int]$LastDataRow,
        [int[]]$NumericColumns,
        [int]$CautionColumn,
        $CautionFlags,
        [int]$KindColumn,
        [bool]$SkipConditionalFormatting = $false
    )
    $dataRange = $Sheet.Range($Sheet.Cells.Item(2, 1), $Sheet.Cells.Item($LastDataRow, $ColumnCount))
    Set-RangeFont -Range $dataRange -Size 10 -Color $script:ColorText -Bold $false
    $dataRange.VerticalAlignment = -4108
    $dataRange.HorizontalAlignment = -4131
    Set-ThinBorder -Range $dataRange -Color $script:ColorLine
    $Sheet.Rows.Item('2:' + $LastDataRow).RowHeight = 18
    foreach ($numericColumn in @($NumericColumns)) {
        $numberRange = $Sheet.Range($Sheet.Cells.Item(2, $numericColumn), $Sheet.Cells.Item($LastDataRow, $numericColumn))
        $numberRange.HorizontalAlignment = -4152
    }
    Set-CautionRuns -Sheet $Sheet -Column $CautionColumn -FirstDataRow 2 -Flags $CautionFlags
    if (-not $SkipConditionalFormatting) {
        Add-MonotoneFormats -Excel $Excel -Range $dataRange -KindColumn $KindColumn -FirstDataRow 2
        $filterRange = $Sheet.Range($Sheet.Cells.Item(1, 1), $Sheet.Cells.Item($LastDataRow, $ColumnCount))
        $filterRange.AutoFilter() | Out-Null
    }
}

function Write-DataTable {
    param(
        $Excel,
        $Sheet,
        [string[]]$Headers,
        [System.Collections.Generic.List[object]]$Rows,
        [int[]]$NumericColumns,
        [int]$CautionColumn,
        [bool[]]$CautionFlags,
        [int]$KindColumn,
        [string]$EmptyText,
        [hashtable]$Widths,
        [int]$TabColor,
        [string]$PrintTitle,
        [bool]$SkipPageSetup = $false,
        [bool]$SkipConditionalFormatting = $false,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null,
        # 日時 (シリアル値) として書く列。年月日と時刻を秒まで表示する
        [int[]]$DateColumns = @()
    )
    $columnCount = $Headers.Count
    Initialize-DataTableHeader -Sheet $Sheet -Headers $Headers -ProgressState $ProgressState

    $lastDataRow = 1
    if ($Rows.Count -eq 0) {
        Write-DataTableEmpty -Sheet $Sheet -ColumnCount $columnCount -EmptyText $EmptyText
        $lastDataRow = 2
    }
    else {
        $lastDataRow = 1 + $Rows.Count
        Set-ColumnFormats -Sheet $Sheet -FirstRow 2 -LastRow $lastDataRow -ColumnCount $columnCount -NumericColumns $NumericColumns -DateColumns $DateColumns
        $matrix = New-CellMatrix -Rows $Rows -Columns $columnCount
        Write-CellMatrix -Sheet $Sheet -StartRow 2 -StartColumn 1 -Matrix $matrix -ProgressState $ProgressState -ProgressCallback $ProgressCallback
        Assert-NotCancelled -ProgressState $ProgressState
        Complete-DataTableBody -Excel $Excel -Sheet $Sheet -ColumnCount $columnCount -LastDataRow $lastDataRow `
            -NumericColumns $NumericColumns -CautionColumn $CautionColumn -CautionFlags $CautionFlags `
            -KindColumn $KindColumn -SkipConditionalFormatting $SkipConditionalFormatting
    }

    Assert-NotCancelled -ProgressState $ProgressState
    Set-PreferredWidths -Sheet $Sheet -ColumnCount $columnCount -Preferred $Widths
    Update-HeaderRowHeight -Sheet $Sheet
    Set-SheetChrome -Excel $Excel -Sheet $Sheet -HeaderTitle $PrintTitle -HeaderRows 1 -TabColor $TabColor -SkipPageSetup $SkipPageSetup
    return $lastDataRow
}

function Format-ByteSizeJa {
    param($Bytes)
    if ($null -eq $Bytes -or "$Bytes" -eq '') {
        return ''
    }
    $text = Format-ByteSize $Bytes
    if ($text -match '^(\d+) B$') {
        return ($Matches[1] + ' バイト')
    }
    return $text
}

function Format-PercentText {
    param($Numerator, $Denominator)
    if ($null -eq $Numerator -or $null -eq $Denominator) {
        return ''
    }
    $den = [decimal]$Denominator
    if ($den -eq 0) {
        return ''
    }
    $pct = ([decimal]$Numerator) * 100 / $den
    $culture = [System.Globalization.CultureInfo]::InvariantCulture
    return [string]::Format($culture, '{0:0.0}%', $pct)
}

function Get-ReclaimPercentText {
    param(
        $ReclaimBytes,
        $TotalBytes,
        $MissingCount
    )
    if ($null -eq $TotalBytes -or "$TotalBytes" -eq '') {
        return ''
    }
    $total = [int64]$TotalBytes
    if ($total -le 0) {
        return ''
    }
    $missing = 0
    if ($null -ne $MissingCount -and "$MissingCount" -ne '') {
        $missing = [int]$MissingCount
    }
    # 構造に無い削除対象があると、分子だけが小さくなり割合が過少になる。
    if ($missing -gt 0) {
        return '一部不明'
    }
    return (Format-PercentText $ReclaimBytes $total)
}

function Add-Int64 {
    param([int64]$Left, [int64]$Right)
    return [int64]([decimal]$Left + [decimal]$Right)
}

function Get-AnalyticsServiceKey {
    param(
        $Tier,
        $Service,
        [string]$Path
    )
    $tierText = [string]$Tier
    $serviceText = [string]$Service
    if (-not [string]::IsNullOrEmpty($tierText) -and -not [string]::IsNullOrEmpty($serviceText) -and $tierText -cne '-' -and $serviceText -cne '-') {
        return ($tierText + '/' + $serviceText)
    }
    if ($Path -cmatch '/(front|back)/logs/([^/]+)') {
        return ($Matches[1] + '/' + $Matches[2])
    }
    return '-'
}

function ConvertTo-DateOrNull {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) {
        return $null
    }
    $matched = [regex]::Match($Text, '(\d{4})-(\d{2})-(\d{2})')
    if (-not $matched.Success) {
        return $null
    }
    try {
        return New-Object datetime ([int]$matched.Groups[1].Value), ([int]$matched.Groups[2].Value), ([int]$matched.Groups[3].Value)
    }
    catch {
        return $null
    }
}

function Get-AgeBucketName {
    param($Days)
    if ($null -eq $Days) {
        return '更新日時不明'
    }
    $n = [int]$Days
    if ($n -le 0) { return '基準日以降' }
    if ($n -le 7) { return '1〜7日前' }
    if ($n -le 30) { return '8〜30日前' }
    if ($n -le 90) { return '31〜90日前' }
    return '91日以上前'
}

function Test-MountCoversPath {
    param([string]$Mount, [string]$Path)
    $mount = [string]$Mount
    $path = [string]$Path
    if ([string]::IsNullOrEmpty($mount)) {
        return $false
    }
    $mount = $mount.TrimEnd('/')
    $path = $path.TrimEnd('/')
    if ([string]::IsNullOrEmpty($mount)) { $mount = '/' }
    if ([string]::IsNullOrEmpty($path)) { $path = '/' }
    if ($mount -ceq '/') { return $true }
    if ($path -ceq $mount) { return $true }
    return $path.StartsWith($mount + '/', [System.StringComparison]::Ordinal)
}

function ConvertTo-DfRow {
    param([string]$Text)
    if ($Text -match '^(Filesystem|ファイルシステム)\b') {
        return $null
    }
    $parts = [regex]::Split($Text.Trim(), '\s+')
    if ($parts.Count -lt 6) {
        return $null
    }
    if ($parts[4] -notmatch '^(\d+)%$') {
        return $null
    }
    $percent = [int]$Matches[1]
    $mount = [string]($parts[5..($parts.Count - 1)] -join ' ')
    return [pscustomobject]@{
        UsePercent = $percent
        Avail      = [string]$parts[3]
        Mount      = $mount.Trim()
        Size       = [string]$parts[1]
        Used       = [string]$parts[2]
        Filesystem = [string]$parts[0]
    }
}

function Select-CoveringItem {
    param(
        $Rows,
        [string]$BasePath,
        [string]$Property
    )
    if ($null -eq $Rows -or $Rows.Count -eq 0) {
        return $null
    }
    $best = $null
    $bestLen = -1
    foreach ($row in $Rows) {
        if ($null -eq $row) { continue }
        $mount = [string]$row.$Property
        if (Test-MountCoversPath -Mount $mount -Path $BasePath) {
            $len = $mount.TrimEnd('/').Length
            if ([string]::IsNullOrEmpty($mount.TrimEnd('/'))) { $len = 1 }
            if ($null -eq $best -or $len -gt $bestLen) {
                $best = $row
                $bestLen = $len
            }
        }
    }
    if ($null -ne $best) { return $best }
    return $Rows[$Rows.Count - 1]
}

function Get-DiskSnapshot {
    param($Lines, [string]$BasePath)
    $dfRows = New-Object System.Collections.Generic.List[object]
    $duRows = New-Object System.Collections.Generic.List[object]
    $failed = $false
    $isApprox = $false
    foreach ($line in $Lines) {
        $text = [string]$line
        if ([string]::IsNullOrWhiteSpace($text)) { continue }
        if ($text -match '取得失敗') { $failed = $true }
        if ($text -match '概算') { $isApprox = $true }
        $trim = $text.Trim()
        if ($trim.StartsWith('---')) { continue }
        if ($trim -match '^(\d+(?:\.\d+)?)([KMGTPEB]i?)?[ \t]+(\S.*)$') {
            $sizeText = [string]$Matches[1]
            if (-not [string]::IsNullOrEmpty([string]$Matches[2])) {
                $sizeText += [string]$Matches[2]
            }
            $duPath = [string]$Matches[3]
            [void]$duRows.Add([pscustomobject]@{
                    SizeText = $sizeText
                    Path     = $duPath.Trim()
                })
            continue
        }
        $df = ConvertTo-DfRow $trim
        if ($null -ne $df) {
            [void]$dfRows.Add($df)
        }
    }
    $duText = ''
    $chosenDu = Select-CoveringItem -Rows $duRows -BasePath $BasePath -Property 'Path'
    if ($null -ne $chosenDu) {
        $duText = ('{0}（{1}）' -f $chosenDu.SizeText, $chosenDu.Path)
        $failed = $false
    }
    $chosenDf = Select-CoveringItem -Rows $dfRows -BasePath $BasePath -Property 'Mount'
    return [pscustomobject]@{
        Df            = $chosenDf
        DuText        = $duText
        Failed        = $failed
        IsApproximate = $isApprox
    }
}

function New-ServiceStat {
    return [pscustomobject]@{
        FileBytes   = [int64]0
        FileCount   = 0
        FileMissing = 0
        DirBytes    = [int64]0
        DirCount    = 0
        DirMissing  = 0
    }
}

function Test-UnixPathWithin {
    param([string]$Child, [string]$Parent)
    if ([string]::IsNullOrEmpty($Parent) -or [string]::IsNullOrEmpty($Child)) {
        return $false
    }
    $parent = $Parent.TrimEnd('/')
    if ($parent.Length -eq 0) {
        $parent = '/'
    }
    $child = $Child.TrimEnd('/')
    if ($child.Length -eq 0) {
        $child = '/'
    }
    if ($parent -ceq '/') {
        return $true
    }
    if ($child -ceq $parent) {
        return $true
    }
    return $child.StartsWith($parent + '/', [System.StringComparison]::Ordinal)
}

function Get-CurrentTargetPath {
    param($Link)
    $target = [string]$Link.Target
    if ($target -match '(?s)^(.*) \((循環シンボリックリンク|リンク先が存在しません|解決不可)') {
        return $Matches[1]
    }
    # 末尾の空白や TSV から復元した改行も Linux のファイル名の一部。
    return $target
}

function Get-OuterProtectedTargets {
    param($Report, $Index)
    # current のリンク先は実パス (readlink -m) で記録される。ベースがシンボリックリンクだと
    # 構造一覧 (論理パス) と食い違うため、ベースの実パスの部分を論理パスへ直してから照合する。
    # 構造一覧に exact で無いパス (ベースより上の親や /、途中リンク先など) も接頭辞判定から捨てない。
    $bases = Get-ReportBaseDirs $Report
    $raw = New-Object System.Collections.Generic.List[string]
    $seenTargets = New-OrdinalSet
    $unmapped = New-Object System.Collections.Generic.List[string]
    $seenUnmapped = New-OrdinalSet
    $coversAllBase = $false

    foreach ($link in $Report.CurrentLinks) {
        if ($link.Warning) {
            continue
        }
        $rawTarget = Get-CurrentTargetPath $link
        if ([string]::IsNullOrEmpty($rawTarget)) {
            continue
        }
        $target = ConvertTo-LogicalReportPath -Path $rawTarget -BaseReal $bases.Real -BaseLogical $bases.Logical
        if ([string]::IsNullOrEmpty($target)) {
            continue
        }
        if ($target.Length -gt 1) { $target = $target.TrimEnd('/') }
        $coversBase = $false
        if ($target -ceq '/') {
            $coversBase = $true
        }
        elseif (-not [string]::IsNullOrEmpty($bases.Logical) -and (Test-UnixPathWithin -Child $bases.Logical -Parent $target)) {
            $coversBase = $true
        }
        elseif (-not [string]::IsNullOrEmpty($bases.Real) -and (Test-UnixPathWithin -Child $bases.Real -Parent $rawTarget)) {
            $coversBase = $true
        }
        if ($coversBase) {
            $coversAllBase = $true
            # ベース全体を覆う場合、論理ベース自体が索引にあればそれも対象に含める
            if (-not [string]::IsNullOrEmpty($bases.Logical) -and $Index.ContainsKey($bases.Logical)) {
                if ($seenTargets.Add($bases.Logical)) {
                    [void]$raw.Add($bases.Logical)
                }
            }
            elseif ($seenTargets.Add($target)) {
                [void]$raw.Add($target)
            }
            continue
        }
        if (-not $Index.ContainsKey($target)) {
            if ($seenUnmapped.Add($rawTarget)) {
                [void]$unmapped.Add($rawTarget)
            }
        }
        if ($seenTargets.Add($target)) {
            [void]$raw.Add($target)
        }
    }
    $sorted = @($raw | Sort-Object { $_.Length }, { $_ })
    $outer = New-Object System.Collections.Generic.List[string]
    $skipped = 0
    foreach ($target in $sorted) {
        if ([string]::IsNullOrEmpty([string]$target)) {
            continue
        }
        # 全組み合わせを比較せず、区切り位置ごとに親パスを集合から検索する。
        $covered = ($target -cne '/' -and $seenTargets.Contains('/'))
        $slash = $target.LastIndexOf('/')
        while (-not $covered -and $slash -gt 0) {
            $covered = $seenTargets.Contains($target.Substring(0, $slash))
            $slash = $target.LastIndexOf('/', $slash - 1)
        }
        if ($covered) {
            $skipped++
        }
        else {
            [void]$outer.Add([string]$target)
        }
    }
    return [pscustomobject]@{
        Targets       = $outer
        Skipped       = $skipped
        CoversAllBase = $coversAllBase
        Unmapped      = $unmapped
    }
}

function Get-TierRollup {
    param($Report, $ByService, [bool]$DepthLimited = $false)
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($tier in @('front', 'back')) {
        $services = 0
        $present = 0
        $bytes = [int64]0
        $reclaim = [int64]0
        $reclaimMissing = 0
        $hasRow = $false
        foreach ($svc in $Report.InventoryServices) {
            if ([string]$svc.Tier -cne $tier) {
                continue
            }
            $hasRow = $true
            $services++
            if ($svc.Exists) {
                $present++
                $bytes = Add-Int64 $bytes ([int64]$svc.Bytes)
            }
        }
        $prefix = $tier + '/'
        foreach ($key in @($ByService.Keys)) {
            if (([string]$key).StartsWith($prefix, [System.StringComparison]::Ordinal)) {
                $stat = $ByService[$key]
                $reclaim = Add-Int64 $reclaim ([int64]$stat.FileBytes)
                $reclaimMissing += [int]$stat.FileMissing
            }
        }
        [void]$rows.Add([pscustomobject]@{
                Tier           = $tier
                HasRow         = $hasRow
                Services       = $services
                Present        = $present
                Bytes          = $bytes
                Reclaim        = $reclaim
                ReclaimMissing = $reclaimMissing
                ReclaimKnown   = -not $DepthLimited
            })
    }
    return $rows
}

# 上位 N 件 (サイズの大きい順、同じサイズはパスの序数順) へ候補を入れる。
# 呼び出し側で「上位に入りうる」と分かったときだけ呼ぶので、件数が多くても呼び出しは少ない。
function Add-TopCandidate {
    param(
        [System.Collections.Generic.List[object]]$List,
        $Entry,
        [int64]$Bytes,
        [int]$Max
    )
    $path = [string]$Entry.Path
    $position = $List.Count
    for ($i = 0; $i -lt $List.Count; $i++) {
        $other = $List[$i]
        if ($Bytes -gt [int64]$other.Bytes -or ($Bytes -eq [int64]$other.Bytes -and [string]::CompareOrdinal($path, [string]$other.Path) -lt 0)) {
            $position = $i
            break
        }
    }
    if ($position -ge $Max) {
        return
    }
    $List.Insert($position, [pscustomobject]@{ Bytes = $Bytes; Path = $path; Entry = $Entry })
    if ($List.Count -gt $Max) {
        $List.RemoveAt($List.Count - 1)
    }
}

function Get-QualityNotes {
    param(
        $Report,
        $Index,
        $OuterTargets,
        # 構造行を走査したときの、サービスのパスごとの件数 (ファイル, ディレクトリ, リンク, その他)
        $ServiceKindCounts,
        $UnmappedProtectedTargets = $null,
        $DeleteScan = $null,
        [string[]]$PrecomputedSummaryRoots = $null
    )
    $notes = New-Object System.Collections.Generic.List[string]
    if ($null -ne $DeleteScan) {
        if ([int]$DeleteScan.DeleteFileDuplicates -gt 0) {
            [void]$notes.Add("削除対象ファイルのパスが $([int]$DeleteScan.DeleteFileDuplicates) 件重複しています。総数は重複を含んだ値です。")
        }
        if ([int]$DeleteScan.DeleteDirDuplicates -gt 0) {
            [void]$notes.Add("削除対象ディレクトリのパスが $([int]$DeleteScan.DeleteDirDuplicates) 件重複しています。総数は重複を含んだ値です。")
        }
    }
    else {
        foreach ($pair in @(
                @{ Name = '削除対象ファイル'; Items = $Report.DeleteFiles },
                @{ Name = '削除対象ディレクトリ'; Items = $Report.DeleteDirs }
            )) {
            $seen = New-OrdinalSet
            $dups = 0
            foreach ($path in $pair.Items) {
                if (-not $seen.Add([string]$path)) {
                    $dups++
                }
            }
            if ($dups -gt 0) {
                [void]$notes.Add("$($pair.Name)のパスが $dups 件重複しています。総数は重複を含んだ値です。")
            }
        }
    }
    $depthLimit = Get-InventoryDepthLimit $Report
    $serviceBelowLimit = $false
    if ($null -ne $depthLimit -and $depthLimit -match '^\d+$' -and [int64]$depthLimit -lt 3) {
        $serviceBelowLimit = $true
    }
    foreach ($svc in $Report.InventoryServices) {
        if (-not $svc.Exists) {
            continue
        }
        $path = [string]$svc.Path
        $label = "$($svc.Tier)/$($svc.Service)"
        $entry = $null
        if (-not $Index.TryGetValue($path, [ref]$entry)) {
            if (-not $serviceBelowLimit) {
                [void]$notes.Add("サービス $label のパスが構造一覧にありません。")
            }
            continue
        }
        if ([int64]$entry.AggBytes -ne [int64]$svc.Bytes) {
            [void]$notes.Add("サービス $label のサイズは $($svc.Bytes) バイトですが、同じパスの構造行は $($entry.AggBytes) バイトです。")
        }
        $files = 0
        $dirs = 0
        $links = 0
        $others = 0
        $counts = $null
        if ($null -ne $ServiceKindCounts -and $ServiceKindCounts.TryGetValue($path.TrimEnd('/'), [ref]$counts)) {
            $files = [int]$counts[0]
            $dirs = [int]$counts[1]
            $links = [int]$counts[2]
            $others = [int]$counts[3]
        }
        if ($files -ne [int]$svc.Files -or $dirs -ne [int]$svc.Dirs -or $links -ne [int]$svc.Links -or $others -ne [int]$svc.Others) {
            [void]$notes.Add("サービス $label の件数（ファイル $($svc.Files)、ディレクトリ $($svc.Dirs)、リンク $($svc.Links)、その他 $($svc.Others)）と、構造行（ファイル $files、ディレクトリ $dirs、リンク $links、その他 $others）が一致しません。")
        }
    }

    # サービス別の削除対象ファイル数 (画面の集計) と、削除対象一覧の件数
    if ($null -ne $DeleteScan -and $null -ne $PrecomputedSummaryRoots) {
        if ($PrecomputedSummaryRoots.Length -gt 0) {
            $summaryIndex = New-OrdinalMap
            for ($i = 0; $i -lt $PrecomputedSummaryRoots.Length; $i++) {
                $summaryIndex[$PrecomputedSummaryRoots[$i]] = $i
            }
            foreach ($summary in $Report.ServiceSummaries) {
                if ($summary.IsTotal) { continue }
                $idxObj = $null
                if ($summaryIndex.TryGetValue(([string]$summary.Path).TrimEnd('/'), [ref]$idxObj)) {
                    $count = [int]$DeleteScan.SummaryDeleteCounts[[int]$idxObj]
                    if ($count -ne [int]$summary.TotalFiles) {
                        [void]$notes.Add("サービス $([string]$summary.Path) の削除対象ファイルは集計が $($summary.TotalFiles) 件、一覧が $count 件です。")
                    }
                }
            }
        }
    }
    else {
        $summaryRoots = New-Object System.Collections.Generic.List[string]
        $summaryRootSet = New-OrdinalSet
        foreach ($summary in $Report.ServiceSummaries) {
            if ($summary.IsTotal) {
                continue
            }
            $root = ([string]$summary.Path).TrimEnd('/')
            if ($summaryRootSet.Add($root)) {
                [void]$summaryRoots.Add($root)
            }
        }
        if ($summaryRoots.Count -gt 0) {
            $prefixes = New-Object 'string[]' $summaryRoots.Count
            $deleteCounts = New-Object 'int[]' $summaryRoots.Count
            for ($i = 0; $i -lt $summaryRoots.Count; $i++) {
                $prefixes[$i] = $summaryRoots[$i] + '/'
            }
            foreach ($path in $Report.DeleteFiles) {
                $text = [string]$path
                for ($i = 0; $i -lt $prefixes.Length; $i++) {
                    if ($text.StartsWith($prefixes[$i], [System.StringComparison]::Ordinal) -or $text -ceq $summaryRoots[$i]) {
                        $deleteCounts[$i]++
                        break
                    }
                }
            }
            foreach ($summary in $Report.ServiceSummaries) {
                if ($summary.IsTotal) {
                    continue
                }
                $count = $deleteCounts[$summaryRoots.IndexOf(([string]$summary.Path).TrimEnd('/'))]
                if ($count -ne [int]$summary.TotalFiles) {
                    [void]$notes.Add("サービス $([string]$summary.Path) の削除対象ファイルは集計が $($summary.TotalFiles) 件、一覧が $count 件です。")
                }
            }
        }
    }

    # 構造一覧へ対応できなかった保護先 (深さ制限が無いときのみ指摘)
    if ($null -eq $depthLimit -and $null -ne $UnmappedProtectedTargets) {
        foreach ($u in @($UnmappedProtectedTargets)) {
            if (-not [string]::IsNullOrWhiteSpace([string]$u)) {
                [void]$notes.Add("保護先を構造一覧のパスへ対応できませんでした: $u")
            }
        }
    }

    # current の保護先の配下にある削除対象は、削除条件と矛盾する
    $targets = @($OuterTargets)
    if ($targets.Count -gt 0) {
        if ($null -ne $DeleteScan) {
            $cPaths = $DeleteScan.ContradictionPaths
            $cIdxs = $DeleteScan.ContradictionTargetIndexes
            for ($ci = 0; $ci -lt $cPaths.Count; $ci++) {
                $ti = [int]$cIdxs[$ci]
                [void]$notes.Add("削除対象 $($cPaths[$ci]) は、current の保護先 $($targets[$ti]) の配下です。削除条件と矛盾します。")
            }
        }
        else {
            $targetTrimmed = New-Object 'string[]' $targets.Count
            $targetPrefixes = New-Object 'string[]' $targets.Count
            for ($i = 0; $i -lt $targets.Count; $i++) {
                $t = ([string]$targets[$i]).TrimEnd('/')
                $targetTrimmed[$i] = $(if ($t.Length -eq 0) { '/' } else { $t })
                $targetPrefixes[$i] = $(if ($t.Length -eq 0) { '/' } else { $t + '/' })
            }
            foreach ($list in @($Report.DeleteFiles, $Report.DeleteDirs)) {
                foreach ($path in $list) {
                    $text = [string]$path
                    for ($i = 0; $i -lt $targets.Count; $i++) {
                        if ($text.StartsWith($targetPrefixes[$i], [System.StringComparison]::Ordinal) -or $text -ceq $targetTrimmed[$i]) {
                            [void]$notes.Add("削除対象 $text は、current の保護先 $($targets[$i]) の配下です。削除条件と矛盾します。")
                            break
                        }
                    }
                }
            }
        }
    }
    return $notes
}

function Get-CleanupAnalytics {
    param(
        $Report,
        $InventoryIndex = $null
    )
    $fastForEntries = $script:ReportFast
    $index = $InventoryIndex
    if ($null -eq $index) {
        $index = $fastForEntries::BuildInventoryIndex($Report.InventoryEntries)
        if ($null -eq $index) {
            $fastForEntries = [CleanupReportFastPs]
            $index = [CleanupReportFastPs]::BuildInventoryIndex($Report.InventoryEntries)
        }
    }
    elseif ($fastForEntries.Name -eq 'CleanupReportFastV1' -and $Report.InventoryEntries.Count -gt 0) {
        $firstNonNull = $null
        foreach ($it in $Report.InventoryEntries) { if ($null -ne $it) { $firstNonNull = $it; break } }
        if ($null -ne $firstNonNull -and $firstNonNull.GetType().Name -ne 'CleanupInventoryEntryV1') {
            $fastForEntries = [CleanupReportFastPs]
        }
    }

    # current のリンク先 (入れ子は外側だけ) と多段リンクの途中。削除一覧チェック・保持の内訳・データ品質で使う
    $bases = Get-ReportBaseDirs $Report
    $outerProtected = Get-OuterProtectedTargets -Report $Report -Index $index
    $targets = @($outerProtected.Targets)
    $targetCount = $targets.Count
    $targetTrim = New-Object 'string[]' $targetCount
    $targetPrefixes = New-Object 'string[]' $targetCount
    for ($i = 0; $i -lt $targetCount; $i++) {
        $t = ([string]$targets[$i]).TrimEnd('/')
        $targetTrim[$i] = $(if ($t.Length -eq 0) { '/' } else { $t })
        $targetPrefixes[$i] = $(if ($t.Length -eq 0) { '/' } else { $t + '/' })
    }

    # 削除の失敗・スキップ詳細 (削除一覧の高速走査で実回収バイトも同時に算出する)
    $blocked = New-OrdinalSet
    $failedFileBytes = [int64]0
    $failedFileKnown = 0
    $failedFileMissing = 0
    $fileIssueCount = 0
    foreach ($issue in $Report.DeleteIssues) {
        $issuePath = [string]$issue.Path
        if ([string]$issue.Status -eq '失敗' -or [string]$issue.Status -eq 'スキップ') {
            [void]$blocked.Add($issuePath)
            if ([string]$issue.Kind -eq 'F') {
                $fileIssueCount++
            }
        }
        if ([string]$issue.Kind -eq 'F' -and [string]$issue.Status -eq '失敗') {
            $entry = $null
            if ($index.TryGetValue($issuePath, [ref]$entry)) {
                $failedFileBytes += [int64]$entry.OwnBytes
                $failedFileKnown++
            }
            else {
                $failedFileMissing++
            }
        }
    }
    $deletionExecuted = [bool]($Report.Deletion.Present -and $null -ne $Report.Deletion.FilesDeleted)
    $fileFailSkip = 0
    foreach ($number in @($Report.Deletion.FilesFailed, $Report.Deletion.FilesSkipped)) {
        if ($null -ne $number) { $fileFailSkip += [int]$number }
    }
    $failOrSkip = $fileFailSkip
    foreach ($number in @($Report.Deletion.DirsFailed, $Report.Deletion.DirsSkipped)) {
        if ($null -ne $number) { $failOrSkip += [int]$number }
    }
    $hasUncountedChunk = (-not [string]::IsNullOrWhiteSpace([string]$Report.Deletion.UncountedChunk)) -or ([string]$Report.Deletion.Status -match '未集計')
    # 未集計チャンクがある中断や、失敗・スキップ件数に対して詳細行が欠けているときは実回収を切り分けしない
    $canAttribute = [bool]($deletionExecuted -and (-not $hasUncountedChunk) -and ($fileFailSkip -eq 0 -or $fileIssueCount -ge $fileFailSkip))

    # サービス集計のルート一覧 (削除一覧との突合用)
    $summaryRootList = New-Object System.Collections.Generic.List[string]
    $summaryRootSet = New-OrdinalSet
    foreach ($summary in $Report.ServiceSummaries) {
        if ($summary.IsTotal) { continue }
        $sRoot = ([string]$summary.Path).TrimEnd('/')
        if ($summaryRootSet.Add($sRoot)) { [void]$summaryRootList.Add($sRoot) }
    }
    $summaryRootArr = New-Object 'string[]' $summaryRootList.Count
    $summaryPrefixArr = New-Object 'string[]' $summaryRootList.Count
    for ($i = 0; $i -lt $summaryRootList.Count; $i++) {
        $summaryRootArr[$i] = $summaryRootList[$i]
        $summaryPrefixArr[$i] = $summaryRootList[$i] + '/'
    }

    # 削除対象一覧の全件走査を高速クラスで 1 回だけ行う
    $delScan = $fastForEntries::ScanDeleteTargetsForAnalytics(
        $Report.DeleteFiles,
        $Report.DeleteDirs,
        $index,
        $summaryRootArr,
        $summaryPrefixArr,
        $targetTrim,
        $targetPrefixes,
        $canAttribute,
        $blocked
    )
    $deleteFileSet = $delScan.DeleteFileSet
    $deleteDirSet = $delScan.DeleteDirSet
    $reclaimFileBytes = [int64]$delScan.ReclaimFileBytes
    $reclaimFileKnown = [int]$delScan.ReclaimFileKnown
    $reclaimFileMissing = [int]$delScan.ReclaimFileMissing
    $reclaimDirBytes = [int64]$delScan.ReclaimDirBytes
    $reclaimDirMissing = [int]$delScan.ReclaimDirMissing
    $freedBytes = [int64]$delScan.FreedBytes
    $freedComplete = [bool]$delScan.FreedComplete
    $byService = New-OrdinalMap
    foreach ($kv in $delScan.ServiceStats.GetEnumerator()) {
        $arr = $kv.Value
        $stat = New-ServiceStat
        $stat.FileBytes = [int64]$arr[0]
        $stat.FileCount = [int]$arr[1]
        $stat.FileMissing = [int]$arr[2]
        $stat.DirBytes = [int64]$arr[3]
        $stat.DirCount = [int]$arr[4]
        $stat.DirMissing = [int]$arr[5]
        $byService[[string]$kv.Key] = $stat
    }

    $snapshot = Get-SnapshotBytes $Report
    $serviceSum = $null
    $largestService = $null
    $runningSum = [int64]0
    $anyService = $false
    foreach ($svc in $Report.InventoryServices) {
        if (-not $svc.Exists) { continue }
        $anyService = $true
        $runningSum = Add-Int64 $runningSum ([int64]$svc.Bytes)
        $replace = $false
        if ($null -eq $largestService) {
            $replace = $true
        }
        elseif ([int64]$svc.Bytes -gt [int64]$largestService.Bytes) {
            $replace = $true
        }
        elseif ([int64]$svc.Bytes -eq [int64]$largestService.Bytes -and [string]::CompareOrdinal([string]$svc.Path, [string]$largestService.Path) -lt 0) {
            $replace = $true
        }
        if ($replace) { $largestService = $svc }
    }
    if ($anyService) { $serviceSum = $runningSum }
    $serviceDiffer = $false
    if ($null -ne $snapshot -and $null -ne $serviceSum -and [int64]$serviceSum -ne [int64]$snapshot) {
        $serviceDiffer = $true
    }
    $largestServiceOut = $null
    if ($null -ne $largestService) {
        $largestServiceOut = [pscustomobject]@{
            Key   = (Get-AnalyticsServiceKey -Tier $largestService.Tier -Service $largestService.Service -Path $largestService.Path)
            Bytes = [int64]$largestService.Bytes
            Path  = [string]$largestService.Path
        }
    }

    $cutoff = $null
    if ($Report.Headers.Contains('削除基準')) {
        $cutoff = ConvertTo-DateOrNull ([string]$Report.Headers['削除基準'])
    }
    $ageOrder = @('基準日以降', '1〜7日前', '8〜30日前', '31〜90日前', '91日以上前', '更新日時不明')

    $linkPathSet = New-OrdinalSet
    foreach ($link in $Report.CurrentLinks) {
        $lp = ConvertTo-LogicalReportPath -Path ([string]$link.Link) -BaseReal $bases.Real -BaseLogical $bases.Logical
        [void]$linkPathSet.Add($lp)
        [void]$linkPathSet.Add([string]$link.Link)
    }
    $intermediateLinkSet = New-OrdinalSet
    if ($Report.PSObject.Properties['IntermediateLinks'] -and $null -ne $Report.IntermediateLinks) {
        foreach ($il in $Report.IntermediateLinks) {
            $ilp = ConvertTo-LogicalReportPath -Path ([string]$il.Link) -BaseReal $bases.Real -BaseLogical $bases.Logical
            [void]$intermediateLinkSet.Add($ilp)
            [void]$intermediateLinkSet.Add([string]$il.Link)
        }
    }

    # サービスのディレクトリ (構造上の所属と保持の内訳に使う)
    $roots = New-Object System.Collections.Generic.List[string]
    $rootSet = New-OrdinalSet
    foreach ($svc in $Report.InventoryServices) {
        if ($svc.Exists -and -not [string]::IsNullOrEmpty([string]$svc.Path)) {
            $root = ([string]$svc.Path).TrimEnd('/')
            if ($rootSet.Add($root)) { [void]$roots.Add($root) }
        }
    }
    if ($roots.Count -eq 0) {
        foreach ($summary in $Report.ServiceSummaries) {
            if ($summary.IsTotal -or $summary.Note -match 'ディレクトリなし' -or [string]::IsNullOrEmpty([string]$summary.Path)) {
                continue
            }
            $root = ([string]$summary.Path).TrimEnd('/')
            if ($rootSet.Add($root)) { [void]$roots.Add($root) }
        }
    }
    $rootCount = $roots.Count
    $rootArr = New-Object 'string[]' $rootCount
    $rootPrefixes = New-Object 'string[]' $rootCount
    for ($i = 0; $i -lt $rootCount; $i++) {
        $rootArr[$i] = $roots[$i]
        $rootPrefixes[$i] = $roots[$i] + '/'
    }

    $depthLimit = Get-InventoryDepthLimit $Report
    $computeRetention = ($null -eq $depthLimit)
    $hasCutoff = ($null -ne $cutoff)
    $cutoffVal = $(if ($hasCutoff) { [datetime]$cutoff } else { [datetime]::MinValue })

    # 構造行の全件走査は高速クラス (C# / PowerShell フォールバック共通契約) で 1 回だけ行う
    $scan = $fastForEntries::ScanInventoryForAnalytics(
        $Report.InventoryEntries,
        $deleteFileSet,
        $linkPathSet,
        $intermediateLinkSet,
        $targetTrim,
        $targetPrefixes,
        ([bool]$outerProtected.CoversAllBase),
        $rootArr,
        $rootPrefixes,
        $hasCutoff,
        $cutoffVal,
        $computeRetention
    )

    $ageRows = New-Object System.Collections.Generic.List[object]
    for ($ai = 0; $ai -lt $ageOrder.Length; $ai++) {
        [void]$ageRows.Add([pscustomobject]@{
                Name        = $ageOrder[$ai]
                FileCount   = [int]$scan.AgeFileCount[$ai]
                Bytes       = [int64]$scan.AgeBytes[$ai]
                DeleteCount = [int]$scan.AgeDeleteCount[$ai]
                DeleteBytes = [int64]$scan.AgeDeleteBytes[$ai]
            })
    }

    $topFiles = New-Object System.Collections.Generic.List[object]
    foreach ($e in $scan.TopFileEntries) {
        [void]$topFiles.Add([pscustomobject]@{
                Path     = [string]$e.Path
                Bytes    = [int64]$e.OwnBytes
                Mtime    = [string]$e.Mtime
                IsDelete = [bool]$deleteFileSet.Contains([string]$e.Path)
            })
    }
    $topDirs = New-Object System.Collections.Generic.List[object]
    foreach ($e in $scan.TopDirEntries) {
        [void]$topDirs.Add([pscustomobject]@{
                Path     = [string]$e.Path
                Bytes    = [int64]$e.AggBytes
                Depth    = [int]$e.Depth
                IsDelete = [bool]$deleteDirSet.Contains([string]$e.Path)
            })
    }
    $largestFile = $null
    if ($topFiles.Count -gt 0) { $largestFile = $topFiles[0] }
    $oldestFile = $null
    if ($null -ne $scan.OldestEntry) {
        $oe = $scan.OldestEntry
        $oldestFile = [pscustomobject]@{
            Path  = [string]$oe.Path
            Mtime = [string]$oe.Mtime
            When  = $(if ($scan.HasOldestWhen) { $scan.OldestWhen } else { $null })
            Bytes = [int64]$oe.OwnBytes
        }
    }
    $heaviest = $null
    foreach ($row in $ageRows) {
        if ([int64]$row.DeleteBytes -gt 0 -and ($null -eq $heaviest -or [int64]$row.DeleteBytes -gt [int64]$heaviest.DeleteBytes)) {
            $heaviest = $row
        }
    }

    $protectedBytes = $null
    $protectedSum = [int64]0
    $protectedKnownCount = 0
    foreach ($target in $targets) {
        $entry = $null
        if ($index.TryGetValue([string]$target, [ref]$entry)) {
            $protectedSum += [int64]$entry.AggBytes
            $protectedKnownCount++
        }
    }
    if ($protectedKnownCount -gt 0) {
        $protectedBytes = $protectedSum
    }
    $retention = $null
    if ($computeRetention) {
        $retention = [pscustomobject]@{
            CandidateCount        = [int]$scan.CandidateCount
            CandidateBytes        = [int64]$scan.CandidateBytes
            FreshCount            = [int]$scan.FreshCount
            FreshBytes            = [int64]$scan.FreshBytes
            ProtectedOldCount     = [int]$scan.ProtectedOldCount
            ProtectedOldBytes     = [int64]$scan.ProtectedOldBytes
            IntermediateLinkCount = [int]$scan.IntermediateLinkCount
            IntermediateLinkBytes = [int64]$scan.IntermediateLinkBytes
            OutsideCount          = [int]$scan.OutsideCount
            OutsideBytes          = [int64]$scan.OutsideBytes
            UnexplainedCount      = [int]$scan.UnexplainedCount
            UnexplainedBytes      = [int64]$scan.UnexplainedBytes
            UnknownCount          = [int]$scan.UnknownCount
            UnknownBytes          = [int64]$scan.UnknownBytes
            TotalFileLinkCount    = [int]$scan.TotalFileLinkCount
        }
    }
    $serviceKindCounts = New-OrdinalMap
    for ($i = 0; $i -lt $rootCount; $i++) {
        $serviceKindCounts[$rootArr[$i]] = $scan.RootKindCounts[$i]
    }
    $tierRows = Get-TierRollup -Report $Report -ByService $byService -DepthLimited ($null -ne $depthLimit)
    $qualityNotes = @(Get-QualityNotes -Report $Report -Index $index -OuterTargets $targets -ServiceKindCounts $serviceKindCounts -UnmappedProtectedTargets $outerProtected.Unmapped -DeleteScan $delScan -PrecomputedSummaryRoots $summaryRootArr)
    $topReclaim = $null
    foreach ($key in @($byService.Keys)) {
        $stat = $byService[$key]
        $reclaimBytes = [int64]$stat.FileBytes
        $replaceTop = $false
        if ($null -eq $topReclaim) {
            $replaceTop = $true
        }
        elseif ($reclaimBytes -gt [int64]$topReclaim.Bytes) {
            $replaceTop = $true
        }
        elseif ($reclaimBytes -eq [int64]$topReclaim.Bytes -and [string]::CompareOrdinal([string]$key, [string]$topReclaim.Key) -lt 0) {
            $replaceTop = $true
        }
        if ($replaceTop) {
            $topReclaim = [pscustomobject]@{
                Key   = [string]$key
                Bytes = $reclaimBytes
                Count = [int]$stat.FileCount
            }
        }
    }
    if ($null -ne $topReclaim -and ([int64]$topReclaim.Bytes -le 0 -or $null -ne $depthLimit)) {
        $topReclaim = $null
    }

    $basePath = ''
    if ($Report.Headers.Contains('対象ベースディレクトリ')) {
        $basePath = ([string]$Report.Headers['対象ベースディレクトリ']).Trim()
    }
    $diskBefore = Get-DiskSnapshot -Lines $Report.DiskBefore -BasePath $basePath
    $diskAfter = Get-DiskSnapshot -Lines $Report.DiskAfter -BasePath $basePath
    $dfPercent = $null
    $dfAvail = ''
    $dfMount = ''
    if ($null -ne $diskBefore.Df) {
        $dfPercent = [int]$diskBefore.Df.UsePercent
        $dfAvail = [string]$diskBefore.Df.Avail
        $dfMount = [string]$diskBefore.Df.Mount
    }

    $consistency = New-Object System.Collections.Generic.List[object]
    $reportedFiles = Get-HeaderInt $Report.Headers '削除対象ファイル総数'
    if ($null -ne $reportedFiles) {
        $fileOk = ([int64]$reportedFiles -eq [int64]$Report.DeleteFiles.Count)
        [void]$consistency.Add([pscustomobject]@{ Name = '削除対象ファイル'; Reported = $reportedFiles; Actual = [int]$Report.DeleteFiles.Count; Ok = $fileOk })
    }
    $reportedDirs = Get-HeaderInt $Report.Headers '削除対象ディレクトリ総数'
    if ($null -ne $reportedDirs) {
        $dirOk = ([int64]$reportedDirs -eq [int64]$Report.DeleteDirs.Count)
        [void]$consistency.Add([pscustomobject]@{ Name = '削除対象ディレクトリ'; Reported = $reportedDirs; Actual = [int]$Report.DeleteDirs.Count; Ok = $dirOk })
    }
    $summaryFiles = 0
    $summaryDirs = 0
    $sawSummary = $false
    foreach ($summary in $Report.ServiceSummaries) {
        if ($summary.IsTotal) { continue }
        $sawSummary = $true
        $summaryFiles += [int]$summary.TotalFiles
        $summaryDirs += [int]$summary.EmptyDirs
    }
    if ($sawSummary -and $null -ne $reportedFiles) {
        $sumOk = ([int64]$reportedFiles -eq [int64]$summaryFiles)
        [void]$consistency.Add([pscustomobject]@{ Name = 'サービス別のファイル合計'; Reported = $reportedFiles; Actual = $summaryFiles; Ok = $sumOk })
    }
    if ($sawSummary -and $null -ne $reportedDirs) {
        $sumDirOk = ([int64]$reportedDirs -eq [int64]$summaryDirs)
        [void]$consistency.Add([pscustomobject]@{ Name = 'サービス別の空ディレクトリ合計'; Reported = $reportedDirs; Actual = $summaryDirs; Ok = $sumDirOk })
    }
    if ($Report.ScanWarningDetails.Count -gt 0) {
        $reportedScan = Get-HeaderInt $Report.Headers 'スキャン警告件数'
        if ($null -ne $reportedScan) {
            $scanOk = ([int64]$reportedScan -eq [int64]$Report.ScanWarningDetails.Count)
            [void]$consistency.Add([pscustomobject]@{ Name = 'スキャン警告詳細'; Reported = $reportedScan; Actual = $Report.ScanWarningDetails.Count; Ok = $scanOk })
        }
    }
    if ($Report.DeleteIssues.Count -gt 0 -and $deletionExecuted) {
        $issueOk = ([int64]$failOrSkip -eq [int64]$Report.DeleteIssues.Count)
        [void]$consistency.Add([pscustomobject]@{ Name = '削除失敗・スキップ'; Reported = $failOrSkip; Actual = $Report.DeleteIssues.Count; Ok = $issueOk })
    }

    return [pscustomobject]@{
        ByService              = $byService
        ReclaimFileBytes       = $reclaimFileBytes
        ReclaimFileKnown       = $reclaimFileKnown
        ReclaimFileMissing     = $reclaimFileMissing
        ReclaimDirBytes        = $reclaimDirBytes
        ReclaimDirCount        = [int]$Report.DeleteDirs.Count
        ReclaimDirMissing      = $reclaimDirMissing
        SnapshotBytes          = $snapshot
        DeletionExecuted       = $deletionExecuted
        CanAttributeFreed      = $canAttribute
        FreedBytes             = $freedBytes
        FreedComplete          = $freedComplete
        FailedFileBytes        = $failedFileBytes
        FailedFileKnown        = $failedFileKnown
        FailedFileMissing      = $failedFileMissing
        LargestService         = $largestServiceOut
        ServiceSumBytes        = $serviceSum
        ServiceBytesDiffer     = $serviceDiffer
        LargestFile            = $largestFile
        OldestFile             = $oldestFile
        HeaviestAge            = $heaviest
        AgeRows                = $ageRows
        TopFiles               = $topFiles
        TopDirs                = $topDirs
        DfUsePercent           = $dfPercent
        DfAvail                = $dfAvail
        DfMount                = $dfMount
        DuBefore               = [string]$diskBefore.DuText
        DuBeforeApproximate    = [bool]$diskBefore.IsApproximate
        DuAfter                = [string]$diskAfter.DuText
        DuAfterApproximate     = [bool]$diskAfter.IsApproximate
        DuAfterFailed          = [bool]$diskAfter.Failed
        ProtectedBytes         = $protectedBytes
        ProtectedNestedSkipped = [int]$outerProtected.Skipped
        Retention              = $retention
        TierRows               = $tierRows
        QualityNotes           = $qualityNotes
        TopReclaim             = $topReclaim
        Consistency            = $consistency
        Findings               = @()
    }
}

function New-CleanupFindings {
    param($Report, $Analytics)
    $lines = New-Object System.Collections.Generic.List[string]
    $depthLimit = Get-InventoryDepthLimit $Report
    if ($null -ne $depthLimit) {
        [void]$lines.Add("注意: 構造一覧は深さ $depthLimit までです。ディレクトリサイズは配下のファイルとシンボリックリンクの見かけサイズの合計ですが、件数、削除見込のサイズ、ファイルの上位と経過日数は、深さ $depthLimit までの行だけが対象です。保持と削除の内訳は出していません。")
    }
    $mode = ''
    if ($Report.Headers.Contains('実行モード')) {
        $mode = [string]$Report.Headers['実行モード']
    }
    $status = ''
    if ($Report.Deletion.Present) {
        $status = [string]$Report.Deletion.Status
    }
    if ($status -match 'キャンセル') {
        [void]$lines.Add('削除はキャンセルされたため、ファイルは削除していません。')
    }
    elseif ($status -match '中断') {
        $duringDeletion = ($status -match '削除の途中') -or (-not [string]::IsNullOrWhiteSpace([string]$Report.Deletion.UncountedChunk)) -or ($null -ne $Report.Deletion.FilesDeleted) -or ($null -ne $Report.Deletion.DirsDeleted)
        if ($duringDeletion) {
            $fDelCount = $(if ($null -ne $Report.Deletion.FilesDeleted) { [int]$Report.Deletion.FilesDeleted } else { 0 })
            $dDelCount = $(if ($null -ne $Report.Deletion.DirsDeleted) { [int]$Report.Deletion.DirsDeleted } else { 0 })
            $deletedAny = (($fDelCount + $dDelCount) -gt 0) -and ($status -notmatch '件数に残る削除はありません')
            if ($deletedAny) {
                $intMsg = '削除の途中で中断されました。一部のファイルまたはディレクトリは削除済みです。下の件数は中断までの結果です。もう一度実行すると、残りを対象に改めて一覧を作ります。'
            }
            else {
                $intMsg = '削除の途中で中断されました。件数に計上された削除はありません。'
            }
            if (-not [string]::IsNullOrWhiteSpace([string]$Report.Deletion.UncountedChunk)) {
                $intMsg += " 未集計チャンクがあります（$($Report.Deletion.UncountedChunk)）。"
            }
            [void]$lines.Add($intMsg)
        }
        else {
            [void]$lines.Add('削除を始める前に中断されたため、ファイルは削除していません。')
        }
    }
    elseif ($mode -match 'レポート出力のみ' -or $status -match 'レポート出力のみ') {
        [void]$lines.Add('このレポートは一覧の出力だけです。削除は実行していません。')
    }
    elseif ($status -match '削除対象なし') {
        [void]$lines.Add('削除対象はなく、削除は実行していません。')
    }
    elseif ($Analytics.DeletionExecuted) {
        [void]$lines.Add('削除を実行済みです。')
    }
    elseif ($mode -match '確認後に削除') {
        [void]$lines.Add('確認のあと削除するモードです。この一覧は削除前のものです。')
    }
    elseif ($Report.DeleteFiles.Count -eq 0 -and $Report.DeleteDirs.Count -eq 0) {
        [void]$lines.Add('削除対象はありません。')
    }
    else {
        [void]$lines.Add('実行モードの記載がありません。')
    }

    if ($null -eq $Analytics.SnapshotBytes) {
        [void]$lines.Add('ベース全体のサイズは記録されていません。')
    }
    else {
        [void]$lines.Add("ベース全体のサイズは $(Format-ByteSizeJa $Analytics.SnapshotBytes)です。")
    }

    if ($Report.DeleteFiles.Count -eq 0 -and [int]$Analytics.ReclaimFileMissing -eq 0) {
        [void]$lines.Add('削除見込のファイルはありません。')
    }
    elseif ([int]$Analytics.ReclaimFileMissing -gt 0) {
        [void]$lines.Add("削除見込のファイルは $($Report.DeleteFiles.Count) 件です。サイズが分かるものは $(Format-ByteSizeJa $Analytics.ReclaimFileBytes)、サイズが不明なものは $($Analytics.ReclaimFileMissing) 件です。割合は一部不明です。")
    }
    else {
        $sentence = "削除見込のファイルは $($Report.DeleteFiles.Count) 件、$(Format-ByteSizeJa $Analytics.ReclaimFileBytes)です。"
        $pct = Get-ReclaimPercentText -ReclaimBytes $Analytics.ReclaimFileBytes -TotalBytes $Analytics.SnapshotBytes -MissingCount $Analytics.ReclaimFileMissing
        if (-not [string]::IsNullOrEmpty($pct)) {
            $sentence += "ベース全体の $pct です。"
        }
        [void]$lines.Add($sentence)
    }

    if ([int]$Analytics.ReclaimDirCount -eq 0) {
        [void]$lines.Add('削除対象のディレクトリはありません。')
    }
    else {
        [void]$lines.Add("削除対象のディレクトリは $($Analytics.ReclaimDirCount) 件です。ディレクトリ配下のサイズは削除対象ファイルと重なるため、削除見込には含めず件数だけを示しています。")
    }

    if ($null -ne $Report.Deletion.FilesDeleted) {
        $skipped = 0
        $failed = 0
        if ($null -ne $Report.Deletion.FilesSkipped) { $skipped = [int]$Report.Deletion.FilesSkipped }
        if ($null -ne $Report.Deletion.FilesFailed) { $failed = [int]$Report.Deletion.FilesFailed }
        [void]$lines.Add("ファイルの結果は、削除 $([int]$Report.Deletion.FilesDeleted) 件、スキップ $skipped 件、失敗 $failed 件です。")
    }
    if ($null -ne $Report.Deletion.DirsDeleted) {
        $skippedDirs = 0
        $failedDirs = 0
        if ($null -ne $Report.Deletion.DirsSkipped) { $skippedDirs = [int]$Report.Deletion.DirsSkipped }
        if ($null -ne $Report.Deletion.DirsFailed) { $failedDirs = [int]$Report.Deletion.DirsFailed }
        [void]$lines.Add("ディレクトリの結果は、削除 $([int]$Report.Deletion.DirsDeleted) 件、スキップ $skippedDirs 件、失敗 $failedDirs 件です。")
    }
    if ([int]$Analytics.FailedFileKnown -gt 0) {
        [void]$lines.Add("失敗したファイルのうち、サイズが分かるものは $(Format-ByteSizeJa $Analytics.FailedFileBytes)です。")
    }
    if ($Analytics.CanAttributeFreed) {
        $knownText = Format-ByteSizeJa $Analytics.FreedBytes
        if ($Analytics.FreedComplete) {
            [void]$lines.Add("削除に成功し、サイズも分かるファイルとリンクは ${knownText}です。")
        }
        else {
            [void]$lines.Add("成功してサイズも分かるファイルとリンクは ${knownText}です。サイズ不明の成功分があるため、空いた合計は確定できません。")
        }
    }
    elseif ($Analytics.DeletionExecuted) {
        if (-not [string]::IsNullOrWhiteSpace([string]$Report.Deletion.UncountedChunk) -or [string]$Report.Deletion.Status -match '未集計') {
            [void]$lines.Add('中断時に未集計チャンクがあるため、実際に空いた容量は切り分けできません。')
        }
        else {
            [void]$lines.Add('失敗またはスキップのパス一覧が不足しているため、実際に空いた容量は切り分けできません。')
        }
    }

    if ($null -ne $Analytics.LargestService) {
        [void]$lines.Add("一番大きいサービスは $($Analytics.LargestService.Key) で、$(Format-ByteSizeJa $Analytics.LargestService.Bytes)です。")
    }
    if ($null -ne $Analytics.SnapshotBytes -and $null -ne $Analytics.ServiceSumBytes) {
        if ($Analytics.ServiceBytesDiffer) {
            [void]$lines.Add("サービス別の合計は $(Format-ByteSizeJa $Analytics.ServiceSumBytes)で、ベース全体は $(Format-ByteSizeJa $Analytics.SnapshotBytes)です。サービス以外のパスがベースに含まれていると、この差が出ます。")
        }
        else {
            [void]$lines.Add("サービス別の合計は $(Format-ByteSizeJa $Analytics.ServiceSumBytes)で、ベース全体と同じです。")
        }
    }
    elseif ($null -ne $Analytics.ServiceSumBytes) {
        [void]$lines.Add("存在するサービス別の合計は $(Format-ByteSizeJa $Analytics.ServiceSumBytes)です（ベース全体のサイズは記録されていないため比較していません）。")
    }
    if ($null -ne $Analytics.LargestFile) {
        $fullPath = [string]$Analytics.LargestFile.Path
        $fileSentence = "一番大きいファイルは $fullPath で、$(Format-ByteSizeJa $Analytics.LargestFile.Bytes)です。"
        if ($null -ne $Analytics.SnapshotBytes -and [int64]$Analytics.SnapshotBytes -gt 0) {
            $fileSentence += "ベース全体の $(Format-PercentText $Analytics.LargestFile.Bytes $Analytics.SnapshotBytes) です。"
        }
        [void]$lines.Add($fileSentence)
    }
    if ($null -ne $Analytics.OldestFile) {
        $fullPath = [string]$Analytics.OldestFile.Path
        [void]$lines.Add("更新日時が一番古いファイルは $fullPath で、$($Analytics.OldestFile.Mtime) です。")
    }
    if ($null -ne $Analytics.HeaviestAge) {
        [void]$lines.Add("経過日数別では、削除見込が最も多いのは「$($Analytics.HeaviestAge.Name)」で、$(Format-ByteSizeJa $Analytics.HeaviestAge.DeleteBytes)です。")
    }
    if ($Report.CurrentLinks.Count -gt 0) {
        $warnLinks = 0
        foreach ($link in $Report.CurrentLinks) {
            if ($link.Warning) { $warnLinks++ }
        }
        [void]$lines.Add("current リンクは $($Report.CurrentLinks.Count) 件です。そのうち注意が必要なものは $warnLinks 件です。")
    }
    if ($null -ne $Analytics.ProtectedBytes) {
        $protectedSentence = "current で保護しているリンク先ディレクトリ（警告のあるものを除く）の配下は、基準日以降の分も含めて $(Format-ByteSizeJa $Analytics.ProtectedBytes)です（サイズが分かるものだけ）。リンク先が入れ子のときは、外側のディレクトリだけを数えています。"
        if ([int]$Analytics.ProtectedNestedSkipped -gt 0) {
            $protectedSentence += "内側にあるため数えなかったリンク先は $($Analytics.ProtectedNestedSkipped) 件です。"
        }
        [void]$lines.Add($protectedSentence)
    }
    if ($null -ne $Analytics.DfUsePercent) {
        $diskSentence = "削除前の使用率は $($Analytics.DfUsePercent)% で、空きは $($Analytics.DfAvail) です。"
        if (-not [string]::IsNullOrEmpty([string]$Analytics.DfMount)) {
            $diskSentence += "マウントは $($Analytics.DfMount) です。"
        }
        $diskSentence += "この使用率はログディレクトリ単体ではなく、このマウントのファイルシステム全体の値です。"
        [void]$lines.Add($diskSentence)
    }
    if (-not [string]::IsNullOrEmpty([string]$Analytics.DuBefore)) {
        $duBeforeText = [string]$Analytics.DuBefore
        if ($Analytics.DuBeforeApproximate) { $duBeforeText += '（一部は概算の可能性）' }
        [void]$lines.Add("削除前の使用量 (du -sh -D) は ${duBeforeText}です。")
    }
    if ($Analytics.DuAfterFailed) {
        [void]$lines.Add('削除後の使用量 (du -sh -D) は取得できていません。')
    }
    elseif (-not [string]::IsNullOrEmpty([string]$Analytics.DuAfter)) {
        $duAfterText = [string]$Analytics.DuAfter
        if ($Analytics.DuAfterApproximate) { $duAfterText += '（一部は概算の可能性）' }
        [void]$lines.Add("削除後の使用量 (du -sh -D) は ${duAfterText}です。")
    }
    elseif ($Analytics.DeletionExecuted) {
        [void]$lines.Add('削除後の使用量 (du -sh -D) は記録されていません。')
    }

    $retention = $Analytics.Retention
    if ($null -ne $retention) {
        $candSentence = "削除対象のファイルとシンボリックリンクは $($retention.CandidateCount) 件、$(Format-ByteSizeJa $retention.CandidateBytes)です"
        if ([int]$Analytics.ReclaimFileMissing -gt 0) {
            $candSentence += "（別途、構造一覧に無い削除対象が $($Analytics.ReclaimFileMissing) 件あり、サイズ不明です）"
        }
        $candSentence += "。基準日以降のため残すもの（8サービスの配下か、current の保護対象に限る）は $($retention.FreshCount) 件、$(Format-ByteSizeJa $retention.FreshBytes)です。"
        [void]$lines.Add($candSentence)
        if ([int]$retention.ProtectedOldCount -gt 0) {
            $keep = "current の保護により残す、基準日より前のファイルとリンクは $($retention.ProtectedOldCount) 件、$(Format-ByteSizeJa $retention.ProtectedOldBytes)です。削除見込には含まれません。"
            if ([int64]$retention.ProtectedOldBytes -gt [int64]$Analytics.ReclaimFileBytes) {
                $keep += "保護で残る古いデータの方が削除見込より大きいので、残している世代が想定どおりか確認してください。"
            }
            [void]$lines.Add($keep)
        }
        else {
            [void]$lines.Add('current の保護により残す、基準日より前のファイルとリンクはありません。')
        }
        if ([int]$retention.IntermediateLinkCount -gt 0) {
            [void]$lines.Add("多段 current リンクの途中にあるリンク自身で基準日より前のものは $($retention.IntermediateLinkCount) 件、$(Format-ByteSizeJa $retention.IntermediateLinkBytes)です（最終リンク先の配下は current の保護に含まれます）。")
        }
        if ([int]$retention.UnexplainedCount -gt 0) {
            [void]$lines.Add("サービス配下で、基準日より前なのに削除対象でも current の保護先でもないものが $($retention.UnexplainedCount) 件、$(Format-ByteSizeJa $retention.UnexplainedBytes)です。スクリプト本体、今回の出力ファイル、ロック、多段リンクの途中（旧形式レポート時）を含みます。それ以外はスキャン結果の確認が必要です。")
        }
        if ([int]$retention.OutsideCount -gt 0) {
            [void]$lines.Add("8つの ECS サービスの外にあるファイルとリンク（当日ファイルも含む）は $($retention.OutsideCount) 件、$(Format-ByteSizeJa $retention.OutsideBytes)です。削除対象にはなりません。")
        }
    }
    if ($null -ne $Analytics.TierRows) {
        foreach ($tierRow in $Analytics.TierRows) {
            if (-not $tierRow.HasRow) {
                [void]$lines.Add("$($tierRow.Tier) のサービス行はありません。比較できるのは、行がある側だけです。")
                continue
            }
            if (-not $tierRow.ReclaimKnown) {
                [void]$lines.Add("$($tierRow.Tier) はサービス $($tierRow.Services) 件のうち $($tierRow.Present) 件が存在し、4サービスのディレクトリサイズ合計は $(Format-ByteSizeJa $tierRow.Bytes)です。構造一覧が深さ制限されているため、削除見込との割合は出していません。")
                continue
            }
            $tierSentence = "$($tierRow.Tier) はサービス $($tierRow.Services) 件のうち $($tierRow.Present) 件が存在し、4サービスのディレクトリサイズ合計は $(Format-ByteSizeJa $tierRow.Bytes)、削除見込は $(Format-ByteSizeJa $tierRow.Reclaim)です。"
            $tierPct = Get-ReclaimPercentText -ReclaimBytes $tierRow.Reclaim -TotalBytes $tierRow.Bytes -MissingCount $tierRow.ReclaimMissing
            if ($tierPct -ceq '一部不明') {
                $tierSentence += '削除見込の割合は一部不明です（サイズ不明の削除対象があります）。'
            }
            elseif (-not [string]::IsNullOrEmpty($tierPct)) {
                $tierSentence += "削除見込は、その合計の $tierPct です。"
            }
            [void]$lines.Add($tierSentence)
        }
    }
    if ($null -ne $Analytics.TopReclaim -and [int64]$Analytics.ReclaimFileBytes -gt 0) {
        $share = Get-ReclaimPercentText -ReclaimBytes $Analytics.TopReclaim.Bytes -TotalBytes $Analytics.ReclaimFileBytes -MissingCount $Analytics.ReclaimFileMissing
        if ($share -ceq '一部不明') {
            [void]$lines.Add("削除見込のうちサイズが分かる分で最も大きいサービスは $($Analytics.TopReclaim.Key) で、$(Format-ByteSizeJa $Analytics.TopReclaim.Bytes)です（サイズ不明があるため見込全体の割合は一部不明です）。")
        }
        else {
            [void]$lines.Add("削除見込のうち最も大きいサービスは $($Analytics.TopReclaim.Key) で、$(Format-ByteSizeJa $Analytics.TopReclaim.Bytes)、見込全体の $share です。")
        }
    }
    if ($Report.ProtectionNotes.Count -gt 0) {
        [void]$lines.Add("current が mid の外を守っている記録が $($Report.ProtectionNotes.Count) 件あります。そのリンク先の古いファイルは削除対象に入りません。スキャンエラーではありません。")
    }
    $qualityCount = 0
    if ($null -ne $Analytics.QualityNotes) {
        $qualityCount = [int]$Analytics.QualityNotes.Count
    }
    if ($qualityCount -gt 0) {
        [void]$lines.Add("サービス行と構造行の不一致、または削除一覧の矛盾（データ品質の照合）が $qualityCount 件あります。分析シートの「データ品質」に差分を書いてあります。")
    }
    elseif ($Report.InventoryServices.Count -gt 0 -or $Report.InventoryEntries.Count -gt 0) {
        [void]$lines.Add('サービス行と構造行の件数およびサイズ（S行とE行の照合）に不一致はありません。')
    }
    [void]$lines.Add('サイズはファイルとシンボリックリンクの見かけバイト数です。リンク先は辿っていません。ディレクトリ自身のメタデータサイズはディレクトリサイズの合計に含めていません。削除見込には、削除対象のファイルとリンク自身のサイズだけを入れ、ディレクトリ配下の集計は入れていません。')
    [void]$lines.Add('これは抽出した標本ではなく、レポートに含まれる範囲の全件です。信頼区間は付けていません。')
    [void]$lines.Add('df の使用率はファイルシステム全体、du の使用量は対象ディレクトリだけの値です。範囲が違うため、そのまま比べることはできません。')

    $mismatch = 0
    foreach ($row in $Analytics.Consistency) {
        if (-not $row.Ok) { $mismatch++ }
    }
    if ($mismatch -gt 0) {
        [void]$lines.Add("見出しと一覧の件数（ヘッダ総数・サービス集計・詳細行数）について、件数の不一致が $mismatch 件あります。概要の注意に内容を書いてあります。")
    }
    else {
        [void]$lines.Add('見出しと一覧の件数（ヘッダ総数・サービス集計・詳細行数）について、件数の不一致はありません。')
    }
    [void]$lines.Add("解析上の注意は $(@($Report.Warnings).Count) 件です。")
    foreach ($line in $lines) {
        Write-Output $line
    }
}

function Write-OverviewSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        $Options = $null
    )
    $skipAnalytics = ($null -ne $Options -and [bool]$Options.SkipAnalytics)
    $skipPageSetup = ($null -ne $Options -and [bool]$Options.SkipPageSetup)
    $Sheet.Cells.Font.Name = $script:FontName
    $Sheet.Cells.Font.Size = 10
    $Sheet.Cells.Font.Color = $script:ColorText

    $title = $Sheet.Range('A1:H1')
    $title.Merge() | Out-Null
    $title.Value2 = 'ログクリーンアップ レポート'
    $title.Interior.Color = $script:ColorAccent
    Set-RangeFont -Range $title -Size 18 -Color $script:ColorWhite -Bold $true
    $title.VerticalAlignment = -4108
    $title.HorizontalAlignment = -4131
    $title.IndentLevel = 1
    $Sheet.Rows.Item(1).RowHeight = 36

    $subtitle = $Sheet.Range('A2:H2')
    $subtitle.Merge() | Out-Null
    if ($skipAnalytics) {
        $subtitle.Value2 = '削除前のスナップショットです（詳細分析の集計はスキップ設定のため省略しています）。'
    }
    else {
        $subtitle.Value2 = '削除前のスナップショットです。件数の整合、データ品質、保持と削除の内訳、front と back の比較、経過日数、削除見込を含みます。'
    }
    $subtitle.Interior.Color = $script:ColorBand
    Set-RangeFont -Range $subtitle -Size 10 -Color $script:ColorText -Bold $false
    $subtitle.VerticalAlignment = -4108
    $subtitle.IndentLevel = 1
    $Sheet.Rows.Item(2).RowHeight = 22

    $section = $Sheet.Range('A4:H4')
    $section.Merge() | Out-Null
    $section.Value2 = '実行情報'
    Set-RangeFont -Range $section -Size 12 -Color $script:ColorAccent -Bold $true
    $section.Borders.Item(9).Color = $script:ColorAccent
    $section.Borders.Item(9).Weight = 3

    $bases = Get-ReportBaseDirs $Report
    $labels = @(
        '実行日時',
        '対象ベースディレクトリ',
        'ベースの実パス',
        '削除基準',
        '除外ルール',
        '削除対象ファイル総数',
        '削除対象ディレクトリ総数',
        'スキャン警告件数'
    )
    for ($index = 0; $index -lt $labels.Count; $index++) {
        $row = 5 + $index
        $labelCell = $Sheet.Cells.Item($row, 1)
        $labelCell.Value2 = $labels[$index]
        $labelCell.Interior.Color = $script:ColorLabel
        Set-RangeFont -Range $labelCell -Size 10 -Color $script:ColorText -Bold $true
        $valueRange = $Sheet.Range($Sheet.Cells.Item($row, 2), $Sheet.Cells.Item($row, 5))
        $valueRange.Merge() | Out-Null
        $raw = ''
        if ($labels[$index] -eq 'ベースの実パス') {
            if ([string]::IsNullOrWhiteSpace($bases.Real) -or $bases.Real -ceq $bases.Logical) {
                $raw = '（論理パスと同じ）'
            }
            else {
                $raw = $bases.Real
            }
        }
        elseif ($Report.Headers.Contains($labels[$index])) {
            $raw = [string]$Report.Headers[$labels[$index]]
        }
        if ([string]::IsNullOrWhiteSpace($raw)) {
            $raw = '（なし）'
        }
        # 「0」なども文字列のまま左寄せでそろえる
        $valueRange.NumberFormat = '@'
        $valueRange.Value2 = ConvertTo-ExcelText $raw
        Set-RangeFont -Range $valueRange -Size 10 -Color $script:ColorText -Bold $false
        $valueRange.WrapText = $true
        $valueRange.VerticalAlignment = -4108
        $block = $Sheet.Range($Sheet.Cells.Item($row, 1), $Sheet.Cells.Item($row, 5))
        Set-ThinBorder -Range $block -Color $script:ColorLine
        # 値の欄は B:E の結合 (24+28+18+24)
        $Sheet.Rows.Item($row).RowHeight = Get-WrappedRowHeight -Text $raw -WidthUnits 94 -MinHeight 20
        if ($labels[$index] -eq 'スキャン警告件数') {
            $count = Get-HeaderInt $Report.Headers 'スキャン警告件数'
            if ($null -ne $count -and $count -gt 0) {
                Set-RangeFont -Range $valueRange -Size 10 -Color $script:ColorWarn -Bold $true
            }
        }
    }

    $modeRow = 5 + $labels.Count
    $modeLabel = $Sheet.Cells.Item($modeRow, 1)
    $modeLabel.Value2 = '実行モード'
    $modeLabel.Interior.Color = $script:ColorLabel
    Set-RangeFont -Range $modeLabel -Size 10 -Color $script:ColorText -Bold $true
    $modeRange = $Sheet.Range($Sheet.Cells.Item($modeRow, 2), $Sheet.Cells.Item($modeRow, 5))
    $modeRange.Merge() | Out-Null
    $modeText = '（記載なし）'
    if ($Report.Headers.Contains('実行モード')) {
        $rawMode = [string]$Report.Headers['実行モード']
        if (-not [string]::IsNullOrWhiteSpace($rawMode)) {
            $modeText = $rawMode
        }
    }
    $modeRange.NumberFormat = '@'
    $modeRange.Value2 = ConvertTo-ExcelText $modeText
    Set-RangeFont -Range $modeRange -Size 10 -Color $script:ColorText -Bold $false
    $modeRange.WrapText = $true
    $modeRange.VerticalAlignment = -4108
    Set-ThinBorder -Range $Sheet.Range($Sheet.Cells.Item($modeRow, 1), $Sheet.Cells.Item($modeRow, 5)) -Color $script:ColorLine
    $Sheet.Rows.Item($modeRow).RowHeight = Get-WrappedRowHeight -Text $modeText -WidthUnits 94 -MinHeight 20

    $kpiTitleRow = $modeRow + 1
    $kpiHeaderRow = $kpiTitleRow + 1
    $kpiValueRow = $kpiHeaderRow + 1
    $kpiUnitRow = $kpiValueRow + 1
    $kpiNoteRow = $kpiUnitRow + 1

    $kpiTitle = $Sheet.Range($Sheet.Cells.Item($kpiTitleRow, 1), $Sheet.Cells.Item($kpiTitleRow, 6))
    $kpiTitle.Merge() | Out-Null
    $kpiTitle.Value2 = '集計'
    Set-RangeFont -Range $kpiTitle -Size 12 -Color $script:ColorAccent -Bold $true
    $kpiTitle.Borders.Item(9).Color = $script:ColorAccent
    $kpiTitle.Borders.Item(9).Weight = 3

    $kpiHeaders = @('削除対象ファイル', '削除対象ディレクトリ', 'ベース全体のサイズ(バイト)', '解析上の注意', '削除見込サイズ(バイト)', '削除見込の割合')
    for ($column = 0; $column -lt $kpiHeaders.Count; $column++) {
        $cell = $Sheet.Cells.Item($kpiHeaderRow, 1 + $column)
        $cell.Value2 = $kpiHeaders[$column]
        $cell.Interior.Color = $script:ColorAccent
        Set-RangeFont -Range $cell -Size 10 -Color $script:ColorWhite -Bold $true
        $cell.HorizontalAlignment = -4108
        $cell.VerticalAlignment = -4108
        $cell.WrapText = $true
    }
    $Sheet.Rows.Item($kpiHeaderRow).RowHeight = 36

    $fileCount = Get-HeaderInt $Report.Headers '削除対象ファイル総数'
    if ($null -eq $fileCount) {
        $fileCount = $Report.DeleteFiles.Count
    }
    $dirCount = Get-HeaderInt $Report.Headers '削除対象ディレクトリ総数'
    if ($null -eq $dirCount) {
        $dirCount = $Report.DeleteDirs.Count
    }
    $snapshotBytes = Get-SnapshotBytes $Report
    $warningCount = @($Report.Warnings).Count

    $Sheet.Cells.Item($kpiValueRow, 1).Value2 = [double]$fileCount
    $Sheet.Cells.Item($kpiValueRow, 2).Value2 = [double]$dirCount
    if ($null -eq $snapshotBytes) {
        $Sheet.Cells.Item($kpiValueRow, 3).Value2 = '（サイズ情報なし）'
        Set-RangeFont -Range $Sheet.Cells.Item($kpiValueRow, 3) -Size 14 -Color $script:ColorWarn -Bold $true
    }
    else {
        $Sheet.Cells.Item($kpiValueRow, 3).Value2 = [double]$snapshotBytes
        $Sheet.Cells.Item($kpiValueRow, 3).NumberFormat = '#,##0'
        Set-RangeFont -Range $Sheet.Cells.Item($kpiValueRow, 3) -Size 16 -Color $script:ColorText -Bold $true
    }
    $Sheet.Cells.Item($kpiValueRow, 4).Value2 = [double]$warningCount
    Set-RangeFont -Range $Sheet.Cells.Item($kpiValueRow, 1) -Size 16 -Color $script:ColorText -Bold $true
    Set-RangeFont -Range $Sheet.Cells.Item($kpiValueRow, 2) -Size 16 -Color $script:ColorText -Bold $true
    if ($warningCount -gt 0) {
        Set-RangeFont -Range $Sheet.Cells.Item($kpiValueRow, 4) -Size 16 -Color $script:ColorWarn -Bold $true
    }
    else {
        Set-RangeFont -Range $Sheet.Cells.Item($kpiValueRow, 4) -Size 16 -Color $script:ColorText -Bold $true
    }
    $reclaimBytes = $null
    $reclaimKnown = 0
    $reclaimMissing = 0
    $reclaimPercent = ''
    if ($null -ne $Report.Analytics) {
        $reclaimKnown = [int]$Report.Analytics.ReclaimFileKnown
        $reclaimMissing = [int]$Report.Analytics.ReclaimFileMissing
        # 削除対象が 1 件以上あるのに 1 件もサイズが分からないとき (旧形式や全件深さ制限外) は 0 にしない
        if ($reclaimKnown -gt 0 -or $reclaimMissing -eq 0) {
            $reclaimBytes = [int64]$Report.Analytics.ReclaimFileBytes
        }
        $reclaimPercent = Get-ReclaimPercentText -ReclaimBytes ([int64]$Report.Analytics.ReclaimFileBytes) -TotalBytes $snapshotBytes -MissingCount $reclaimMissing
    }
    if ($null -eq $reclaimBytes) {
        if ($skipAnalytics) {
            $Sheet.Cells.Item($kpiValueRow, 5).Value2 = '（分析スキップ）'
            Set-RangeFont -Range $Sheet.Cells.Item($kpiValueRow, 5) -Size 12 -Color $script:ColorText -Bold $false
        }
        else {
            $Sheet.Cells.Item($kpiValueRow, 5).Value2 = '（サイズ情報なし）'
            Set-RangeFont -Range $Sheet.Cells.Item($kpiValueRow, 5) -Size 14 -Color $script:ColorWarn -Bold $true
        }
    }
    else {
        $Sheet.Cells.Item($kpiValueRow, 5).Value2 = [double]$reclaimBytes
        $Sheet.Cells.Item($kpiValueRow, 5).NumberFormat = '#,##0'
        Set-RangeFont -Range $Sheet.Cells.Item($kpiValueRow, 5) -Size 16 -Color $script:ColorText -Bold $true
    }
    $Sheet.Cells.Item($kpiValueRow, 6).NumberFormat = '@'
    if ($reclaimPercent -ceq '一部不明') {
        $Sheet.Cells.Item($kpiValueRow, 6).Value2 = '一部不明'
        Set-RangeFont -Range $Sheet.Cells.Item($kpiValueRow, 6) -Size 12 -Color $script:ColorWarn -Bold $true
    }
    else {
        $Sheet.Cells.Item($kpiValueRow, 6).Value2 = $reclaimPercent
        Set-RangeFont -Range $Sheet.Cells.Item($kpiValueRow, 6) -Size 16 -Color $script:ColorText -Bold $true
    }
    foreach ($column in 1, 2, 4) {
        $Sheet.Cells.Item($kpiValueRow, $column).NumberFormat = '#,##0'
    }
    $kpiValues = $Sheet.Range($Sheet.Cells.Item($kpiValueRow, 1), $Sheet.Cells.Item($kpiValueRow, 6))
    $kpiValues.HorizontalAlignment = -4108
    $kpiValues.VerticalAlignment = -4108
    $kpiValues.Interior.Color = $script:ColorAlt
    Set-ThinBorder -Range $Sheet.Range($Sheet.Cells.Item($kpiHeaderRow, 1), $Sheet.Cells.Item($kpiValueRow, 6)) -Color $script:ColorLine
    $Sheet.Rows.Item($kpiValueRow).RowHeight = 28

    $percentCaption = ''
    if ($reclaimPercent -ceq '一部不明') {
        $percentCaption = 'サイズ不明あり'
    }
    elseif (-not [string]::IsNullOrEmpty($reclaimPercent)) {
        $percentCaption = 'ベース全体との比'
    }
    $reclaimUnitText = Format-ByteSize $reclaimBytes
    if ($null -ne $reclaimBytes -and $reclaimMissing -gt 0) {
        $reclaimUnitText += '（一部不明）'
    }
    $units = @('件', '件', (Format-ByteSize $snapshotBytes), '件', $reclaimUnitText, $percentCaption)
    for ($column = 0; $column -lt $units.Count; $column++) {
        $unitCell = $Sheet.Cells.Item($kpiUnitRow, 1 + $column)
        $unitCell.Value2 = $units[$column]
        Set-RangeFont -Range $unitCell -Size 9 -Color $script:ColorText -Bold $false
        $unitCell.HorizontalAlignment = -4108
    }

    $kpiNote = $Sheet.Range($Sheet.Cells.Item($kpiNoteRow, 1), $Sheet.Cells.Item($kpiNoteRow, 8))
    $kpiNote.Merge() | Out-Null
    $kpiNote.Value2 = '※「解析上の注意」はスキャン警告件数とは別です。保護範囲の注意、解析の注記、件数の不一致を含みます。'
    Set-RangeFont -Range $kpiNote -Size 9 -Color $script:ColorText -Bold $false
    $kpiNote.WrapText = $true
    $Sheet.Rows.Item($kpiNoteRow).RowHeight = 18

    $warnTitleRow = $kpiNoteRow + 2
    $warnTitle = $Sheet.Range($Sheet.Cells.Item($warnTitleRow, 1), $Sheet.Cells.Item($warnTitleRow, 8))
    $warnTitle.Merge() | Out-Null
    $warnTitle.Value2 = '解析上の注意・警告'
    Set-RangeFont -Range $warnTitle -Size 12 -Color $script:ColorAccent -Bold $true
    $warnTitle.Borders.Item(9).Color = $script:ColorAccent
    $warnTitle.Borders.Item(9).Weight = 3

    $warningItems = @($Report.Warnings)
    if ($warningItems.Count -eq 0) {
        $none = $Sheet.Range($Sheet.Cells.Item($warnTitleRow + 1, 1), $Sheet.Cells.Item($warnTitleRow + 1, 8))
        $none.Merge() | Out-Null
        $none.Value2 = '（なし）'
        Set-RangeFont -Range $none -Size 10 -Color $script:ColorText -Bold $false
        $legendRow = $warnTitleRow + 3
    }
    else {
        for ($index = 0; $index -lt $warningItems.Count; $index++) {
            $row = $warnTitleRow + 1 + $index
            $itemText = [string]$warningItems[$index]
            $range = $Sheet.Range($Sheet.Cells.Item($row, 1), $Sheet.Cells.Item($row, 8))
            $range.Merge() | Out-Null
            $range.NumberFormat = '@'
            $range.Value2 = ConvertTo-ExcelText $itemText
            # 保護範囲（エラーではない）はスキャン警告・失敗と視覚的に分け、本文色太字とする
            if ($itemText.StartsWith('保護範囲（エラーではない）:', [System.StringComparison]::Ordinal)) {
                Set-RangeFont -Range $range -Size 10 -Color $script:ColorText -Bold $true
            }
            else {
                Set-RangeFont -Range $range -Size 10 -Color $script:ColorWarn -Bold $true
            }
            $range.WrapText = $true
            $range.VerticalAlignment = -4108
            # 結合セルは高さが自動調整されないため、A:H の幅 (172) から行数を見積もる。太字は少し広く数える
            $Sheet.Rows.Item($row).RowHeight = Get-WrappedRowHeight -Text $itemText -WidthUnits 160 -MinHeight 20
        }
        $legendRow = $warnTitleRow + 2 + $warningItems.Count
    }

    $legend = $Sheet.Range($Sheet.Cells.Item($legendRow, 1), $Sheet.Cells.Item($legendRow, 8))
    $legend.Merge() | Out-Null
    $legend.Value2 = '書式: 本文は Meiryo UI / #333333。見出しはミッドナイトネイビー #1A2B4C。警告・注意はバーガンディ #800020（保護範囲の注意はエラーではないため本文色太字）。地色は白とグレーのモノトーンです。'
    Set-RangeFont -Range $legend -Size 9 -Color $script:ColorText -Bold $false
    $legend.WrapText = $true
    $Sheet.Rows.Item($legendRow).RowHeight = 32

    $findingStart = $legendRow + 2
    $findingTitle = $Sheet.Range($Sheet.Cells.Item($findingStart, 1), $Sheet.Cells.Item($findingStart, 8))
    $findingTitle.Merge() | Out-Null
    $findingTitle.Value2 = '所見'
    Set-RangeFont -Range $findingTitle -Size 12 -Color $script:ColorAccent -Bold $true
    $findingTitle.Borders.Item(9).Color = $script:ColorAccent
    $findingTitle.Borders.Item(9).Weight = 3
    $Sheet.Rows.Item($findingStart).RowHeight = 22
    $findings = $null
    if ($null -ne $Report.Analytics) {
        $findings = $Report.Analytics.Findings
    }
    $lastFindingRow = $findingStart + 1
    if ($null -eq $findings -or $findings.Count -eq 0) {
        $noneFinding = $Sheet.Range($Sheet.Cells.Item($findingStart + 1, 1), $Sheet.Cells.Item($findingStart + 1, 8))
        $noneFinding.Merge() | Out-Null
        if ($skipAnalytics) {
            $noneFinding.Value2 = '詳細分析の集計をスキップしたため、所見は出力していません。'
        }
        else {
            $noneFinding.Value2 = '（なし）'
        }
        Set-RangeFont -Range $noneFinding -Size 10 -Color $script:ColorText -Bold $false -Italic $true
    }
    else {
        for ($index = 0; $index -lt $findings.Count; $index++) {
            $row = $findingStart + 1 + $index
            $range = $Sheet.Range($Sheet.Cells.Item($row, 1), $Sheet.Cells.Item($row, 8))
            $range.Merge() | Out-Null
            $range.NumberFormat = '@'
            $range.Value2 = ConvertTo-ExcelText $findings[$index]
            Set-RangeFont -Range $range -Size 10 -Color $script:ColorText -Bold $false
            $range.WrapText = $true
            $range.VerticalAlignment = -4108
            $Sheet.Rows.Item($row).RowHeight = Get-WrappedRowHeight -Text ([string]$findings[$index]) -WidthUnits 168 -MinHeight 20
            $lastFindingRow = $row
        }
    }

    if (Test-HasCustomExportOptions -Options $Options) {
        $optionLines = @(Get-ExportOptionsSummaryLines -Options $Options)
        if ($optionLines.Count -gt 0) {
            $optStart = $lastFindingRow + 2
            $optTitle = $Sheet.Range($Sheet.Cells.Item($optStart, 1), $Sheet.Cells.Item($optStart, 8))
            $optTitle.Merge() | Out-Null
            $optTitle.Value2 = 'Excel出力条件'
            Set-RangeFont -Range $optTitle -Size 12 -Color $script:ColorAccent -Bold $true
            $optTitle.Borders.Item(9).Color = $script:ColorAccent
            $optTitle.Borders.Item(9).Weight = 3
            $Sheet.Rows.Item($optStart).RowHeight = 22
            for ($index = 0; $index -lt $optionLines.Count; $index++) {
                $row = $optStart + 1 + $index
                $range = $Sheet.Range($Sheet.Cells.Item($row, 1), $Sheet.Cells.Item($row, 8))
                $range.Merge() | Out-Null
                $range.NumberFormat = '@'
                $range.Value2 = ConvertTo-ExcelText $optionLines[$index]
                Set-RangeFont -Range $range -Size 10 -Color $script:ColorText -Bold $false
                $range.WrapText = $true
                $range.VerticalAlignment = -4108
                $Sheet.Rows.Item($row).RowHeight = Get-WrappedRowHeight -Text ([string]$optionLines[$index]) -WidthUnits 168 -MinHeight 20
            }
        }
    }

    Set-PreferredWidths -Sheet $Sheet -ColumnCount 8 -Preferred @{
        1 = 28; 2 = 24; 3 = 28; 4 = 18; 5 = 24; 6 = 18; 7 = 14; 8 = 18
    }
    Set-SheetChrome -Excel $Excel -Sheet $Sheet -HeaderTitle '概要' -HeaderRows 2 -TabColor $script:ColorAccent -SkipPageSetup $skipPageSetup
}

function Write-ServiceSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        $Options = $null,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null
    )
    $skipAnalytics = ($null -ne $Options -and [bool]$Options.SkipAnalytics)
    $skipPageSetup = ($null -ne $Options -and [bool]$Options.SkipPageSetup)
    $skipCondFmt = ($null -ne $Options -and [bool]$Options.SkipConditionalFormatting)
    $depthLimit = Get-InventoryDepthLimit $Report
    $hasNumericDepth = ($null -ne $depthLimit -and $depthLimit -match '^\d+$')

    $hSize = $(if ($hasNumericDepth) { '削除前ディレクトリサイズ(バイト) (全深度の配下合計)' } else { '削除前ディレクトリサイズ(バイト)' })
    $hFiles = $(if ($hasNumericDepth) { "ファイル数 (深さ $depthLimit まで)" } else { 'ファイル数' })
    $hDirs = $(if ($hasNumericDepth) { "ディレクトリ数 (深さ $depthLimit まで)" } else { 'ディレクトリ数' })
    $hLinks = $(if ($hasNumericDepth) { "シンボリックリンク数 (深さ $depthLimit まで)" } else { 'シンボリックリンク数' })
    $hOthers = $(if ($hasNumericDepth) { "その他の数 (深さ $depthLimit まで)" } else { 'その他の数' })
    $hDelFiles = $(if ($hasNumericDepth) { '削除対象ファイル数 (全深度)' } else { '削除対象ファイル数' })
    $hDelNonMid = $(if ($hasNumericDepth) { '削除対象ファイル (mid以外・全深度)' } else { '削除対象ファイル (mid以外)' })
    $hDelMid = $(if ($hasNumericDepth) { '削除対象ファイル (mid配下・全深度)' } else { '削除対象ファイル (mid配下)' })
    $hDelDirs = $(if ($hasNumericDepth) { '削除対象ディレクトリ数 (全深度)' } else { '削除対象ディレクトリ数' })
    $hRecBytes = $(if ($skipAnalytics) { '削除見込サイズ(バイト)（分析スキップ）' } elseif ($hasNumericDepth) { "削除見込サイズ(バイト) (深さ $depthLimit まで)" } else { '削除見込サイズ(バイト)' })
    $hRecText = $(if ($skipAnalytics) { '削除見込の表示サイズ（分析スキップ）' } else { '削除見込の表示サイズ' })
    $hRecPct = $(if ($skipAnalytics) { '削除見込の割合（分析スキップ）' } else { '削除見込の割合' })

    $headers = @(
        'Tier', 'ECSサービス', '対象パス', '状態',
        $hSize, '表示サイズ',
        $hFiles, $hDirs, $hLinks, $hOthers,
        $hDelFiles, $hDelNonMid, $hDelMid, $hDelDirs,
        $hRecBytes, $hRecText, $hRecPct
    )
    $rows = New-Object System.Collections.Generic.List[object]
    $flags = New-Object System.Collections.Generic.List[bool]
    $merged = Get-MergedServiceRows $Report
    # 0=バイト, 1..8=ファイル数から空ディレクトリまで, 9=削除見込ファイル
    $totals = @(0L, 0L, 0L, 0L, 0L, 0L, 0L, 0L, 0L, 0L)
    $hasColTotal = @($false, $false, $false, $false, $false, $false, $false, $false, $false, $false)
    $displayedFileMissing = 0
    $hasSize = $false
    foreach ($item in $merged) {
        $tier = '-'
        $service = '-'
        $path = ''
        $status = '存在'
        $bytes = $null
        $files = $null
        $dirs = $null
        $links = $null
        $others = $null
        if ($null -ne $item.Inventory) {
            $tier = [string]$item.Inventory.Tier
            $service = [string]$item.Inventory.Service
            $path = [string]$item.Inventory.Path
            $bytes = [int64]$item.Inventory.Bytes
            $files = [int]$item.Inventory.Files
            $dirs = [int]$item.Inventory.Dirs
            $links = [int]$item.Inventory.Links
            $others = [int]$item.Inventory.Others
            if (-not $item.Inventory.Exists) {
                if ($null -ne $item.Summary -and $item.Summary.Note -match '別FSのため未走査') {
                    $status = '別FSのため未走査'
                }
                elseif ($null -ne $item.Summary -and $item.Summary.Note -match 'リンク異常のため未走査') {
                    $status = 'リンク異常のため未走査'
                }
                else {
                    $status = 'ディレクトリなし'
                }
            }
            $hasSize = $true
        }
        elseif ($null -ne $item.Summary) {
            $path = [string]$item.Summary.Path
            $parsed = Get-TierServiceFromPath $path
            $tier = $parsed.Tier
            $service = $parsed.Service
            if ($item.Summary.Note -match '別FSのため未走査') {
                $status = '別FSのため未走査'
            }
            elseif ($item.Summary.Note -match 'リンク異常のため未走査') {
                $status = 'リンク異常のため未走査'
            }
            elseif ($item.Summary.Note -match 'ディレクトリなし') {
                $status = 'ディレクトリなし'
            }
        }
        $deleteTotal = $null
        $nonMid = $null
        $mid = $null
        $emptyDirs = $null
        if ($null -ne $item.Summary) {
            $deleteTotal = [int]$item.Summary.TotalFiles
            $nonMid = [int]$item.Summary.NonMidFiles
            $mid = [int]$item.Summary.MidFiles
            $emptyDirs = [int]$item.Summary.EmptyDirs
        }
        $displayService = $service
        if ($displayService -eq '-') {
            $displayService = '対象外'
        }
        $sizeText = ''
        $sizeCell = ''
        if ($null -ne $bytes) {
            $sizeCell = [double]$bytes
            $sizeText = Format-ByteSize $bytes
            $totals[0] += [int64]$bytes
            $hasColTotal[0] = $true
        }
        $countValues = @($files, $dirs, $links, $others, $deleteTotal, $nonMid, $mid, $emptyDirs)
        $cells = @(
            (ConvertTo-ExcelText $tier),
            (ConvertTo-ExcelText $displayService),
            (ConvertTo-ExcelText $path),
            (ConvertTo-ExcelText $status),
            $sizeCell,
            (ConvertTo-ExcelText $sizeText)
        )
        for ($index = 0; $index -lt $countValues.Count; $index++) {
            if ($null -eq $countValues[$index]) {
                $cells += ''
            }
            else {
                $cells += [double]$countValues[$index]
                $totals[$index + 1] = Add-Int64 ([int64]$totals[$index + 1]) ([int64]$countValues[$index])
                $hasColTotal[$index + 1] = $true
            }
        }
        if ($skipAnalytics) {
            $cells += ''
            $cells += ''
            $cells += ''
        }
        else {
            $reclaim = [int64]0
            $fileCountSvc = 0
            $fileMissing = 0
            $serviceKey = Get-AnalyticsServiceKey -Tier $tier -Service $service -Path $path
            if ($null -ne $Report.Analytics -and $Report.Analytics.ByService.ContainsKey($serviceKey)) {
                $stat = $Report.Analytics.ByService[$serviceKey]
                $reclaim = [int64]$stat.FileBytes
                $fileCountSvc = [int]$stat.FileCount
                $fileMissing = [int]$stat.FileMissing
            }
            $displayedFileMissing += $fileMissing
            if ($Report.InventoryEntries.Count -eq 0 -and $fileMissing -gt 0 -and $fileCountSvc -eq $fileMissing) {
                $cells += ''
                $cells += ''
                $cells += ''
            }
            else {
                $totals[9] = Add-Int64 ([int64]$totals[9]) $reclaim
                $hasColTotal[9] = $true
                $cells += [double]$reclaim
                $cells += (ConvertTo-ExcelText (Format-ByteSize $reclaim))
                $pctText = ''
                if ($null -ne $bytes) {
                    $pctText = Get-ReclaimPercentText -ReclaimBytes $reclaim -TotalBytes $bytes -MissingCount $fileMissing
                }
                $cells += (ConvertTo-ExcelText $pctText)
            }
        }
        [void]$rows.Add($cells)
        [void]$flags.Add((Test-CautionText $status))
    }
    $last = Write-DataTable -Excel $Excel -Sheet $Sheet -Headers $headers -Rows $rows `
        -NumericColumns @(5, 7, 8, 9, 10, 11, 12, 13, 14, 15) -CautionColumn 4 -CautionFlags $flags.ToArray() `
        -KindColumn 0 -EmptyText 'ECSサービスの情報はありません。' `
        -Widths @{ 1 = 12; 2 = 16; 3 = 72; 4 = 18; 5 = 26; 6 = 16; 7 = 16; 8 = 18; 9 = 22; 10 = 16; 11 = 20; 12 = 22; 13 = 22; 14 = 22; 15 = 24; 16 = 20; 17 = 18 } `
        -TabColor $script:ColorAccent -PrintTitle 'ECSサービス' `
        -SkipPageSetup $skipPageSetup -SkipConditionalFormatting $skipCondFmt `
        -ProgressState $ProgressState -ProgressCallback $ProgressCallback
    if ($rows.Count -gt 0) {
        $totalRow = $last + 1
        # 合計行もデータ行と同じ表示形式にする (割合の「20.0%」を数値へ変えない)
        Set-ColumnFormats -Sheet $Sheet -FirstRow $totalRow -LastRow $totalRow -ColumnCount $headers.Count -NumericColumns @(5, 7, 8, 9, 10, 11, 12, 13, 14, 15)
        $Sheet.Cells.Item($totalRow, 1).Value2 = $(if ($hasSize) { '存在するサービスの合計' } else { '合計' })
        if ($hasColTotal[0]) {
            $Sheet.Cells.Item($totalRow, 5).Value2 = [double]$totals[0]
            $Sheet.Cells.Item($totalRow, 6).Value2 = Format-ByteSize $totals[0]
        }
        $maxTotalIndex = $(if ($skipAnalytics) { $totals.Count - 1 } else { $totals.Count })
        for ($index = 1; $index -lt $maxTotalIndex; $index++) {
            if ($hasColTotal[$index]) {
                $Sheet.Cells.Item($totalRow, (6 + $index)).Value2 = [double]$totals[$index]
            }
        }
        if ($skipAnalytics) {
            $Sheet.Cells.Item($totalRow, 15).NumberFormat = '@'
            $Sheet.Cells.Item($totalRow, 15).Value2 = '詳細分析をスキップしたため空欄'
        }
        else {
            if ($hasColTotal[9]) {
                $Sheet.Cells.Item($totalRow, 16).Value2 = Format-ByteSize $totals[9]
            }
            if ($hasColTotal[0] -and $hasColTotal[9]) {
                $Sheet.Cells.Item($totalRow, 17).Value2 = Get-ReclaimPercentText -ReclaimBytes $totals[9] -TotalBytes $totals[0] -MissingCount $displayedFileMissing
            }
        }
        $totalRange = $Sheet.Range($Sheet.Cells.Item($totalRow, 1), $Sheet.Cells.Item($totalRow, $headers.Count))
        $totalRange.Interior.Color = $script:ColorBand
        Set-RangeFont -Range $totalRange -Size 10 -Color $script:ColorText -Bold $true
        Set-ThinBorder -Range $totalRange -Color $script:ColorLine
        $totalRange.Borders.Item(8).Color = $script:ColorAccent
        $totalRange.Borders.Item(8).Weight = 3
        foreach ($column in 5, 7, 8, 9, 10, 11, 12, 13, 14, 15) {
            if (-not ($skipAnalytics -and $column -eq 15)) {
                $Sheet.Cells.Item($totalRow, $column).NumberFormat = '#,##0'
                $Sheet.Cells.Item($totalRow, $column).HorizontalAlignment = -4152
            }
        }
        $Sheet.Rows.Item($totalRow).RowHeight = 20
    }
}

function Get-FilteredTreeEntries {
    param(
        $Entries,
        [int]$TreeMaxDepth = -1,
        [bool]$TreeDirsOnly = $false
    )
    $filtered = New-Object System.Collections.Generic.List[object]
    if ($null -eq $Entries) {
        return ,$filtered
    }
    foreach ($entry in $Entries) {
        if ($TreeMaxDepth -ge 0 -and [int]$entry.Depth -gt $TreeMaxDepth) {
            continue
        }
        if ($TreeDirsOnly -and [string]$entry.Kind -ne 'D') {
            continue
        }
        [void]$filtered.Add($entry)
    }
    return ,$filtered
}

function Write-TreeSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        $Options = $null,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null
    )
    $treeMaxDepth = -1
    $treeDirsOnly = $false
    $skipPageSetup = $false
    $skipCondFmt = $false
    if ($null -ne $Options) {
        $treeMaxDepth = [int]$Options.TreeMaxDepth
        $treeDirsOnly = [bool]$Options.TreeDirsOnly
        $skipPageSetup = [bool]$Options.SkipPageSetup
        $skipCondFmt = [bool]$Options.SkipConditionalFormatting
    }
    $headers = @('深さ', '種別', 'Tier', 'ECSサービス', 'ツリー', 'パス', '削除前サイズ(バイト) ※ディレクトリは配下の合計', '表示サイズ', '更新日時', 'リンク先')
    $columnCount = $headers.Count
    $numericColumns = @(1, 7)
    $entries = $Report.InventoryEntries
    $fast = $script:ReportFast
    if ($fast.Name -eq 'CleanupReportFastV1' -and $null -ne $entries -and $entries.Count -gt 0) {
        foreach ($eItem in $entries) {
            if ($null -ne $eItem) {
                if ($eItem.GetType().Name -ne 'CleanupInventoryEntryV1') { $fast = [CleanupReportFastPs] }
                break
            }
        }
    }
    # 行は数十万〜百万になりうる。行の文字列化は補助クラスで固定サイズの塊ごとに行い、
    # 塊ごとに Excel へ書く (一覧を 2 回コピーしない)
    $rowCount = [int]$fast::CountTreeRows($entries, $treeMaxDepth, $treeDirsOnly)
    $labels = [string[]]@('ディレクトリ', 'ファイル', 'シンボリックリンク', 'その他', '対象外')
    Initialize-DataTableHeader -Sheet $Sheet -Headers $headers -ProgressState $ProgressState
    if ($rowCount -eq 0) {
        $emptyText = 'ディレクトリ構造はレポートに含まれていません。'
        if ($entries.Count -gt 0) {
            $emptyText = '指定された抽出条件（最大深さ / ディレクトリのみ）に一致する項目はありません。'
        }
        Write-DataTableEmpty -Sheet $Sheet -ColumnCount $columnCount -EmptyText $emptyText
    }
    else {
        $lastDataRow = 1 + $rowCount
        Set-ColumnFormats -Sheet $Sheet -FirstRow 2 -LastRow $lastDataRow -ColumnCount $columnCount -NumericColumns $numericColumns -DateColumns @(9)
        $chunkRows = Get-ChunkRowCount -Columns $columnCount
        $chunk = New-Object 'object[,]' $chunkRows, $columnCount
        $next = 0
        $written = 0
        while ($written -lt $rowCount) {
            Assert-NotCancelled -ProgressState $ProgressState
            $filled = [int]$fast::FillTreeChunk($entries, $next, $treeMaxDepth, $treeDirsOnly, $chunk, $labels, [ref]$next)
            if ($filled -le 0) {
                break
            }
            Write-SheetChunk -Sheet $Sheet -StartRow (2 + $written) -Chunk $chunk -Rows $filled -Columns $columnCount
            $written += $filled
            if ($null -ne $ProgressCallback) {
                & $ProgressCallback $written $rowCount
            }
        }
        Assert-NotCancelled -ProgressState $ProgressState
        Complete-DataTableBody -Excel $Excel -Sheet $Sheet -ColumnCount $columnCount -LastDataRow $lastDataRow `
            -NumericColumns $numericColumns -CautionColumn 0 -CautionFlags $null -KindColumn 2 -SkipConditionalFormatting $skipCondFmt
    }
    $printTitle = 'ディレクトリ構造'
    $titleNotes = New-Object System.Collections.Generic.List[string]
    if ($treeMaxDepth -ge 0) {
        [void]$titleNotes.Add("深さ $treeMaxDepth まで")
    }
    if ($treeDirsOnly) {
        [void]$titleNotes.Add('ディレクトリのみ')
    }
    if ($titleNotes.Count -gt 0) {
        $printTitle = 'ディレクトリ構造 (' + ($titleNotes -join '・') + ')'
    }
    Assert-NotCancelled -ProgressState $ProgressState
    Set-PreferredWidths -Sheet $Sheet -ColumnCount $columnCount -Preferred @{ 1 = 10; 2 = 20; 3 = 12; 4 = 16; 5 = 36; 6 = 72; 7 = 24; 8 = 16; 9 = 20; 10 = 48 }
    Update-HeaderRowHeight -Sheet $Sheet
    Set-SheetChrome -Excel $Excel -Sheet $Sheet -HeaderTitle $printTitle -HeaderRows 1 -TabColor $script:ColorTabMuted -SkipPageSetup $skipPageSetup
}

function Write-DiskSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        $Options = $null,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null
    )
    $skipPageSetup = ($null -ne $Options -and [bool]$Options.SkipPageSetup)
    $skipCondFmt = ($null -ne $Options -and [bool]$Options.SkipConditionalFormatting)
    $headers = @('区分', '内容')
    $rows = New-Object System.Collections.Generic.List[object]
    $flags = New-Object System.Collections.Generic.List[bool]
    foreach ($line in $Report.DiskBefore) {
        [void]$rows.Add(@('削除前', (ConvertTo-ExcelText $line)))
        [void]$flags.Add((Test-CautionText $line))
    }
    if ($Report.DiskAfter.Count -gt 0) {
        foreach ($line in $Report.DiskAfter) {
            [void]$rows.Add(@('削除後', (ConvertTo-ExcelText $line)))
            [void]$flags.Add((Test-CautionText $line))
        }
    }
    elseif ($Report.DiskBefore.Count -gt 0) {
        [void]$rows.Add(@('削除後', '削除後のディスク容量は記録されていません。'))
        [void]$flags.Add($false)
    }
    [void](Write-DataTable -Excel $Excel -Sheet $Sheet -Headers $headers -Rows $rows `
            -NumericColumns @() -CautionColumn 2 -CautionFlags $flags.ToArray() `
            -KindColumn 0 -EmptyText 'ディスク容量は記録されていません。' `
            -Widths @{ 1 = 14; 2 = 100 } `
            -TabColor $script:ColorTabMuted -PrintTitle 'ディスク容量' `
            -SkipPageSetup $skipPageSetup -SkipConditionalFormatting $skipCondFmt `
            -ProgressState $ProgressState -ProgressCallback $ProgressCallback)
}

function Write-TargetSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        [System.Collections.Generic.List[string]]$Paths,
        [bool]$DirectorySize,
        [string]$EmptyText,
        [int]$TabColor,
        [string]$PrintTitle,
        $Options = $null,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null,
        $InventoryIndex = $null
    )
    $skipPageSetup = ($null -ne $Options -and [bool]$Options.SkipPageSetup)
    $skipCondFmt = ($null -ne $Options -and [bool]$Options.SkipConditionalFormatting)
    $sizeHeader = '削除前サイズ(バイト)'
    if ($DirectorySize) {
        $sizeHeader = '配下を含む集計サイズ(バイト)'
    }
    $headers = @('パス', 'Tier', 'ECSサービス', $sizeHeader, '表示サイズ', '更新日時', '備考')
    $columnCount = $headers.Count
    $numericColumns = @(4)
    $fast = $script:ReportFast
    if ($fast.Name -eq 'CleanupReportFastV1' -and $Report.InventoryEntries.Count -gt 0) {
        foreach ($eItem in $Report.InventoryEntries) {
            if ($null -ne $eItem) {
                if ($eItem.GetType().Name -ne 'CleanupInventoryEntryV1') { $fast = [CleanupReportFastPs] }
                break
            }
        }
    }
    $index = $InventoryIndex
    if ($null -eq $index) {
        $index = Get-InventoryIndex $Report
    }
    $labels = [string[]]@('対象外', 'サイズ情報なし')
    # [0] 構造一覧にある行の自身のサイズの合計, [1] 構造一覧にある行数, [2] ない行数
    $totals = New-Object 'long[]' 3
    $missingRows = New-Object 'System.Collections.Generic.List[int]'
    $inventoryPresent = ($Report.InventoryEntries.Count -gt 0)
    $rowCount = $Paths.Count
    Initialize-DataTableHeader -Sheet $Sheet -Headers $headers -ProgressState $ProgressState
    $last = 2
    if ($rowCount -eq 0) {
        Write-DataTableEmpty -Sheet $Sheet -ColumnCount $columnCount -EmptyText $EmptyText
    }
    else {
        $last = 1 + $rowCount
        # 合計行も同じ表示形式にする
        Set-ColumnFormats -Sheet $Sheet -FirstRow 2 -LastRow ($last + 1) -ColumnCount $columnCount -NumericColumns $numericColumns -DateColumns @(6)
        $chunkRows = Get-ChunkRowCount -Columns $columnCount
        $chunk = New-Object 'object[,]' $chunkRows, $columnCount
        $next = 0
        $written = 0
        while ($written -lt $rowCount) {
            Assert-NotCancelled -ProgressState $ProgressState
            $filled = [int]$fast::FillTargetChunk($Paths, $next, $index, $DirectorySize, $inventoryPresent, $chunk, $labels, $totals, $missingRows, [ref]$next)
            if ($filled -le 0) {
                break
            }
            Write-SheetChunk -Sheet $Sheet -StartRow (2 + $written) -Chunk $chunk -Rows $filled -Columns $columnCount
            $written += $filled
            if ($null -ne $ProgressCallback) {
                & $ProgressCallback $written $rowCount
            }
        }
        $flags = New-Object 'bool[]' $rowCount
        foreach ($missingRow in $missingRows) {
            $flags[$missingRow] = $true
        }
        Assert-NotCancelled -ProgressState $ProgressState
        Complete-DataTableBody -Excel $Excel -Sheet $Sheet -ColumnCount $columnCount -LastDataRow $last `
            -NumericColumns $numericColumns -CautionColumn 7 -CautionFlags $flags -KindColumn 0 -SkipConditionalFormatting $skipCondFmt
    }
    Assert-NotCancelled -ProgressState $ProgressState
    Set-PreferredWidths -Sheet $Sheet -ColumnCount $columnCount -Preferred @{ 1 = 72; 2 = 12; 3 = 16; 4 = 24; 5 = 16; 6 = 20; 7 = 40 }
    Update-HeaderRowHeight -Sheet $Sheet
    Set-SheetChrome -Excel $Excel -Sheet $Sheet -HeaderTitle $PrintTitle -HeaderRows 1 -TabColor $TabColor -SkipPageSetup $skipPageSetup

    if ($rowCount -gt 0) {
        $ownSum = [int64]$totals[0]
        $knownCount = [int64]$totals[1]
        $missingCount = [int64]$totals[2]
        $totalRow = $last + 1
        $Sheet.Cells.Item($totalRow, 1).Value2 = '合計'
        if ($DirectorySize) {
            # 各行は配下を含む集計で、入れ子のディレクトリは同じファイルを重ねて数える。
            # 合計すると二重計上になるため数値は出さず、件数だけを書く。
            $totalNote = "ディレクトリ $rowCount 件 (サイズが分かるもの $knownCount 件"
            if ($missingCount -gt 0) {
                $totalNote += " / サイズ不明 $missingCount 件"
            }
            $totalNote += ')。各行は配下を含む集計で、入れ子では配下が重なるため合計していません。配下のファイルは「削除対象ファイル」の合計に含まれます。'
        }
        else {
            if ($knownCount -gt 0) {
                $Sheet.Cells.Item($totalRow, 4).Value2 = [double]$ownSum
                $Sheet.Cells.Item($totalRow, 4).HorizontalAlignment = -4152
                $Sheet.Cells.Item($totalRow, 5).Value2 = Format-ByteSize $ownSum
            }
            $totalNote = "ファイル $rowCount 件 (サイズが分かるもの $knownCount 件"
            if ($missingCount -gt 0) {
                $totalNote += " / サイズ不明 $missingCount 件。合計はサイズが分かるものだけです"
            }
            $totalNote += ')'
        }
        $Sheet.Cells.Item($totalRow, 7).Value2 = $totalNote
        $totalRange = $Sheet.Range($Sheet.Cells.Item($totalRow, 1), $Sheet.Cells.Item($totalRow, 7))
        $totalRange.Interior.Color = $script:ColorBand
        Set-RangeFont -Range $totalRange -Size 10 -Color $script:ColorText -Bold $true
        Set-ThinBorder -Range $totalRange -Color $script:ColorLine
        $totalRange.Borders.Item(8).Color = $script:ColorAccent
        $totalRange.Borders.Item(8).Weight = 3
        $Sheet.Cells.Item($totalRow, 7).WrapText = $true
        $Sheet.Rows.Item($totalRow).RowHeight = Get-WrappedRowHeight -Text $totalNote -WidthUnits 40 -MinHeight 20
    }
}

# 結合しないセルや結合範囲の幅 (列幅の合計) に収めるための行の高さ。
# Excel は結合セルの高さを自動調整しないため、文字数から行数を見積もる。
# 全角文字は半角 2 文字分として数える。
function Get-WrappedRowHeight {
    param(
        [string]$Text,
        [double]$WidthUnits,
        [double]$LineHeight = 15.0,
        [double]$MinHeight = 20.0
    )
    if ([string]::IsNullOrEmpty($Text) -or $WidthUnits -le 0) {
        return $MinHeight
    }
    $usable = [Math]::Max(1.0, $WidthUnits - 2.0)
    $lines = 0
    foreach ($part in $Text.Split([char]10)) {
        $units = 0
        foreach ($ch in $part.ToCharArray()) {
            if ([int]$ch -lt 128) {
                $units += 1
            }
            else {
                $units += 2
            }
        }
        $lines += [int][Math]::Max(1, [Math]::Ceiling($units / $usable))
    }
    $height = [Math]::Max($MinHeight, $lines * $LineHeight + 5.0)
    return [Math]::Min(409.0, $height)
}

function Write-LinkSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        $Options = $null,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null
    )
    $skipPageSetup = ($null -ne $Options -and [bool]$Options.SkipPageSetup)
    $skipCondFmt = ($null -ne $Options -and [bool]$Options.SkipConditionalFormatting)
    $headers = @('リンクパス', 'リンク先', '判定')
    $rows = New-Object System.Collections.Generic.List[object]
    $flags = New-Object System.Collections.Generic.List[bool]
    # [保護範囲の注意] の「: 」より後ろを序数完全一致で照合する (末尾部分一致による誤判定を防ぐ)
    $outsideNoteSet = New-OrdinalSet
    foreach ($note in $Report.ProtectionNotes) {
        $noteText = [string]$note
        $sepIndex = $noteText.IndexOf(': ')
        if ($sepIndex -ge 0) {
            [void]$outsideNoteSet.Add($noteText.Substring($sepIndex + 2).Trim())
        }
    }
    foreach ($link in $Report.CurrentLinks) {
        $target = Get-CurrentTargetPath $link
        $judgement = '保護 (リンク先とその配下を削除しません)'
        if ($link.Warning) {
            $rawTarget = [string]$link.Target
            if ($rawTarget -match '循環シンボリックリンク') {
                $judgement = '循環シンボリックリンク (リンク自体だけを保護)'
                $target = ''
            }
            elseif ($rawTarget -match 'リンク先が存在しません') {
                $judgement = 'リンク先が存在しません (リンク自体だけを保護)'
            }
            elseif ($rawTarget -match '解決不可') {
                $judgement = 'リンク先を解決できません (リンク自体だけを保護)'
                $target = ''
            }
            else {
                $judgement = $rawTarget
            }
        }
        else {
            if ($outsideNoteSet.Contains([string]$link.Raw)) {
                $judgement = '保護 (mid の外。リンク先とその配下を削除しません)'
            }
        }
        [void]$rows.Add(@(
                (ConvertTo-ExcelText $link.Link),
                (ConvertTo-ExcelText $target),
                (ConvertTo-ExcelText $judgement)
            ))
        [void]$flags.Add([bool]$link.Warning)
    }
    [void](Write-DataTable -Excel $Excel -Sheet $Sheet -Headers $headers -Rows $rows `
            -NumericColumns @() -CautionColumn 3 -CautionFlags $flags.ToArray() `
            -KindColumn 0 -EmptyText 'current シンボリックリンクは検出されませんでした。' `
            -Widths @{ 1 = 72; 2 = 72; 3 = 48 } `
            -TabColor $script:ColorTabMuted -PrintTitle 'currentリンク' `
            -SkipPageSetup $skipPageSetup -SkipConditionalFormatting $skipCondFmt `
            -ProgressState $ProgressState -ProgressCallback $ProgressCallback)
}

function Write-ResultSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        $Options = $null,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null
    )
    $skipPageSetup = ($null -ne $Options -and [bool]$Options.SkipPageSetup)
    $skipCondFmt = ($null -ne $Options -and [bool]$Options.SkipConditionalFormatting)
    $headers = @('項目', '値', '理由・補足')
    $rows = New-Object System.Collections.Generic.List[object]
    $flags = New-Object System.Collections.Generic.List[bool]
    $deletion = $Report.Deletion
    if (-not $deletion.Present -and $Report.DeleteIssues.Count -eq 0) {
        [void]$rows.Add(@('ステータス', '削除結果はまだ記録されていません。', '確認待ちのまま取得したレポート、または途中で止まった実行の可能性があります。'))
        [void]$flags.Add($false)
    }
    else {
        $pairs = @(
            @('削除完了日時', $deletion.FinishedAt),
            @('中断日時', $deletion.InterruptedAt),
            @('ステータス', $deletion.Status),
            @('削除済みファイル数', $deletion.FilesDeleted),
            @('ファイル スキップ', $deletion.FilesSkipped),
            @('ファイル 失敗', $deletion.FilesFailed),
            @('削除済みディレクトリ数', $deletion.DirsDeleted),
            @('ディレクトリ スキップ', $deletion.DirsSkipped),
            @('ディレクトリ 失敗', $deletion.DirsFailed),
            @('未集計チャンク', $deletion.UncountedChunk)
        )
        foreach ($pair in $pairs) {
            if ($null -eq $pair[1] -or [string]$pair[1] -eq '') {
                continue
            }
            $valueText = [string]$pair[1]
            [void]$rows.Add(@((ConvertTo-ExcelText $pair[0]), (ConvertTo-ExcelText $valueText), ''))
            $caution = $false
            if ($pair[0] -match '失敗|スキップ') {
                $number = ConvertTo-Int64OrNull $valueText
                if ($null -ne $number -and $number -gt 0) {
                    $caution = $true
                }
            }
            if ($pair[0] -eq '未集計チャンク') {
                $caution = $true
            }
            if ($pair[0] -eq 'ステータス' -and (Test-CautionText $valueText)) {
                $caution = $true
            }
            [void]$flags.Add($caution)
        }
        foreach ($issue in $Report.DeleteIssues) {
            $label = [string]$issue.Status + [string]$issue.Kind
            if ([string]$issue.Kind -eq 'F' -and [string]$issue.Status -eq '失敗') { $label = '失敗ファイル' }
            elseif ([string]$issue.Kind -eq 'F' -and [string]$issue.Status -eq 'スキップ') { $label = 'スキップファイル' }
            elseif ([string]$issue.Kind -eq 'D' -and [string]$issue.Status -eq '失敗') { $label = '失敗ディレクトリ' }
            elseif ([string]$issue.Kind -eq 'D' -and [string]$issue.Status -eq 'スキップ') { $label = 'スキップディレクトリ' }
            $reason = ''
            if ($issue.PSObject.Properties['Reason']) {
                $reason = [string]$issue.Reason
            }
            [void]$rows.Add(@((ConvertTo-ExcelText $label), (ConvertTo-ExcelText $issue.Path), (ConvertTo-ExcelText $reason)))
            [void]$flags.Add($true)
        }
    }
    $tab = $script:ColorTabMuted
    if ($flags.Contains($true)) {
        $tab = $script:ColorWarn
    }
    [void](Write-DataTable -Excel $Excel -Sheet $Sheet -Headers $headers -Rows $rows `
            -NumericColumns @() -CautionColumn 2 -CautionFlags $flags.ToArray() `
            -KindColumn 0 -EmptyText '削除結果はありません。' `
            -Widths @{ 1 = 28; 2 = 72; 3 = 56 } `
            -TabColor $tab -PrintTitle '削除結果' `
            -SkipPageSetup $skipPageSetup -SkipConditionalFormatting $skipCondFmt `
            -ProgressState $ProgressState -ProgressCallback $ProgressCallback)
}

function Write-AnalysisHeading {
    param($Sheet, [int]$Row, [string]$Text, [int]$Columns)
    $range = $Sheet.Range($Sheet.Cells.Item($Row, 1), $Sheet.Cells.Item($Row, $Columns))
    $range.Merge() | Out-Null
    $range.Value2 = $Text
    Set-RangeFont -Range $range -Size 12 -Color $script:ColorAccent -Bold $true
    $range.Borders.Item(9).Color = $script:ColorAccent
    $range.Borders.Item(9).Weight = 3
    $Sheet.Rows.Item($Row).RowHeight = 22
    return ($Row + 1)
}

function Write-AnalysisNoteLine {
    param($Sheet, [int]$Row, [string]$Text, [int]$Columns)
    $range = $Sheet.Range($Sheet.Cells.Item($Row, 1), $Sheet.Cells.Item($Row, $Columns))
    $range.Merge() | Out-Null
    $range.NumberFormat = '@'
    $range.Value2 = ConvertTo-ExcelText $Text
    Set-RangeFont -Range $range -Size 9 -Color $script:ColorText -Bold $false
    $range.WrapText = $true
    $range.VerticalAlignment = -4108
    $Sheet.Rows.Item($Row).RowHeight = Get-WrappedRowHeight -Text $Text -WidthUnits 160 -MinHeight 18
    return ($Row + 1)
}

function Write-InlineTable {
    param(
        $Sheet,
        [int]$StartRow,
        [string[]]$Headers,
        [System.Collections.Generic.List[object]]$Rows,
        [int[]]$NumericColumns,
        [int]$CautionColumn,
        [int]$MergeLastColumnTo = 0,
        [hashtable]$WrapColumnWidths = $null
    )
    $columnCount = $Headers.Count
    $displayEndCol = [Math]::Max($columnCount, $MergeLastColumnTo)
    $headerMatrix = New-Object 'object[,]' 1, $columnCount
    for ($column = 0; $column -lt $columnCount; $column++) {
        $headerMatrix[0, $column] = $Headers[$column]
    }
    Write-CellMatrix -Sheet $Sheet -StartRow $StartRow -StartColumn 1 -Matrix $headerMatrix
    if ($MergeLastColumnTo -gt $columnCount) {
        $Sheet.Range($Sheet.Cells.Item($StartRow, $columnCount), $Sheet.Cells.Item($StartRow, $MergeLastColumnTo)).Merge() | Out-Null
    }
    $headerRange = $Sheet.Range($Sheet.Cells.Item($StartRow, 1), $Sheet.Cells.Item($StartRow, $displayEndCol))
    $headerRange.Interior.Color = $script:ColorAccent
    Set-RangeFont -Range $headerRange -Size 10 -Color $script:ColorWhite -Bold $true
    $headerRange.HorizontalAlignment = -4108
    $headerRange.VerticalAlignment = -4108
    $headerRange.WrapText = $true
    Set-ThinBorder -Range $headerRange -Color $script:ColorAccent
    $Sheet.Rows.Item($StartRow).RowHeight = 22

    $last = $StartRow
    if ($Rows.Count -eq 0) {
        $last = $StartRow + 1
        $empty = $Sheet.Range($Sheet.Cells.Item($last, 1), $Sheet.Cells.Item($last, $displayEndCol))
        $empty.Merge() | Out-Null
        $empty.Value2 = '（なし）'
        Set-RangeFont -Range $empty -Size 10 -Color $script:ColorText -Bold $false -Italic $true
        $empty.Interior.Color = $script:ColorAlt
        Set-ThinBorder -Range $empty -Color $script:ColorLine
        $Sheet.Rows.Item($last).RowHeight = 18
    }
    else {
        Set-ColumnFormats -Sheet $Sheet -FirstRow ($StartRow + 1) -LastRow ($StartRow + $Rows.Count) -ColumnCount $columnCount -NumericColumns $NumericColumns
        $matrix = New-CellMatrix -Rows $Rows -Columns $columnCount
        Write-CellMatrix -Sheet $Sheet -StartRow ($StartRow + 1) -StartColumn 1 -Matrix $matrix
        $last = $StartRow + $Rows.Count
        if ($MergeLastColumnTo -gt $columnCount) {
            for ($offset = 0; $offset -lt $Rows.Count; $offset++) {
                $mr = $StartRow + 1 + $offset
                $Sheet.Range($Sheet.Cells.Item($mr, $columnCount), $Sheet.Cells.Item($mr, $MergeLastColumnTo)).Merge() | Out-Null
            }
        }
        $dataRange = $Sheet.Range($Sheet.Cells.Item($StartRow + 1, 1), $Sheet.Cells.Item($last, $displayEndCol))
        Set-RangeFont -Range $dataRange -Size 10 -Color $script:ColorText -Bold $false
        $dataRange.VerticalAlignment = -4108
        Set-ThinBorder -Range $dataRange -Color $script:ColorLine
        $Sheet.Rows.Item((($StartRow + 1).ToString() + ':' + $last)).RowHeight = 18
        foreach ($numericColumn in $NumericColumns) {
            $numberRange = $Sheet.Range($Sheet.Cells.Item($StartRow + 1, $numericColumn), $Sheet.Cells.Item($last, $numericColumn))
            $numberRange.NumberFormat = '#,##0'
            $numberRange.HorizontalAlignment = -4152
        }
        if ($null -ne $WrapColumnWidths -and $WrapColumnWidths.Count -gt 0) {
            foreach ($wcKey in @($WrapColumnWidths.Keys)) {
                $wc = [int]$wcKey
                if ($wc -ge 1 -and $wc -le $columnCount) {
                    $wrapEndCol = $(if ($wc -eq $columnCount -and $MergeLastColumnTo -gt $columnCount) { $MergeLastColumnTo } else { $wc })
                    $Sheet.Range($Sheet.Cells.Item($StartRow + 1, $wc), $Sheet.Cells.Item($last, $wrapEndCol)).WrapText = $true
                }
            }
            for ($offset = 0; $offset -lt $Rows.Count; $offset++) {
                $source = @($Rows[$offset])
                $maxH = 18.0
                foreach ($wcKey in @($WrapColumnWidths.Keys)) {
                    $wc = [int]$wcKey
                    $wUnits = [double]$WrapColumnWidths[$wcKey]
                    if ($wc -ge 1 -and $wc -le $source.Count) {
                        $h = Get-WrappedRowHeight -Text ([string]$source[$wc - 1]) -WidthUnits $wUnits -MinHeight 18
                        if ($h -gt $maxH) { $maxH = $h }
                    }
                }
                if ($maxH -gt 18.0) {
                    $Sheet.Rows.Item($StartRow + 1 + $offset).RowHeight = $maxH
                }
            }
        }
        if ($CautionColumn -gt 0) {
            for ($offset = 0; $offset -lt $Rows.Count; $offset++) {
                $source = @($Rows[$offset])
                $flag = $false
                if ($CautionColumn -le $source.Count -and ([string]$source[$CautionColumn - 1] -match '不一致')) {
                    $flag = $true
                }
                if ($flag) {
                    $cell = $Sheet.Cells.Item($StartRow + 1 + $offset, $CautionColumn)
                    $cell.Font.Name = $script:FontName
                    $cell.Font.Color = $script:ColorWarn
                    $cell.Font.Bold = $true
                }
            }
        }
    }
    return ($last + 2)
}

function Write-AnalysisSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        $Options = $null,
        $ProgressState = $null
    )
    $skipPageSetup = ($null -ne $Options -and [bool]$Options.SkipPageSetup)
    $Sheet.Cells.Font.Name = $script:FontName
    $Sheet.Cells.Font.Size = 10
    $Sheet.Cells.Font.Color = $script:ColorText
    $width = 7
    $title = $Sheet.Range($Sheet.Cells.Item(1, 1), $Sheet.Cells.Item(1, $width))
    $title.Merge() | Out-Null
    $title.Value2 = '分析'
    $title.Interior.Color = $script:ColorAccent
    Set-RangeFont -Range $title -Size 16 -Color $script:ColorWhite -Bold $true
    $title.VerticalAlignment = -4108
    $title.IndentLevel = 1
    $Sheet.Rows.Item(1).RowHeight = 30

    $note = $Sheet.Range($Sheet.Cells.Item(2, 1), $Sheet.Cells.Item(2, $width))
    $note.Merge() | Out-Null
    $note.Value2 = '削除見込は、削除対象のファイルとシンボリックリンクの見かけサイズです。ディレクトリの配下を含む集計サイズは足していません。経過日数は、削除基準日の日付と更新日の日付の差です。'
    Set-RangeFont -Range $note -Size 10 -Color $script:ColorText -Bold $false
    $note.WrapText = $true
    $note.VerticalAlignment = -4108
    $Sheet.Rows.Item(2).RowHeight = 32

    $analytics = $Report.Analytics
    $row = 4
    if ($null -eq $analytics) {
        $Sheet.Cells.Item($row, 1).Value2 = '分析データはありません。'
        Set-SheetChrome -Excel $Excel -Sheet $Sheet -HeaderTitle '分析' -HeaderRows 1 -TabColor $script:ColorAccent -SkipPageSetup $skipPageSetup
        return
    }

    $inlineHeaderRows = New-Object System.Collections.Generic.List[int]

    Assert-NotCancelled -ProgressState $ProgressState
    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text '件数の整合' -Columns $width
    $consistencyRows = New-Object System.Collections.Generic.List[object]
    foreach ($item in $analytics.Consistency) {
        if ($null -eq $item) { continue }
        $reported = '記載なし'
        if ($null -ne $item.Reported) { $reported = [string]$item.Reported }
        $judge = '一致'
        if (-not $item.Ok) { $judge = '不一致' }
        [void]$consistencyRows.Add(@($item.Name, $reported, [double]$item.Actual, $judge))
    }
    [void]$inlineHeaderRows.Add($row)
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row -Headers @('項目', 'レポートの件数', '一覧の件数', '判定') `
        -Rows $consistencyRows -NumericColumns @(3) -CautionColumn 4

    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text 'データ品質' -Columns $width
    $qualityRows = New-Object System.Collections.Generic.List[object]
    foreach ($qualityNote in @($analytics.QualityNotes)) {
        if ([string]::IsNullOrWhiteSpace([string]$qualityNote)) { continue }
        [void]$qualityRows.Add(@((ConvertTo-ExcelText ([string]$qualityNote))))
    }
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row -Headers @('内容') -Rows $qualityRows -NumericColumns @() -CautionColumn 0 `
        -MergeLastColumnTo $width -WrapColumnWidths @{ 1 = 168 }

    Assert-NotCancelled -ProgressState $ProgressState
    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text '保持と削除の内訳' -Columns $width
    $retentionRows = New-Object System.Collections.Generic.List[object]
    $retention = $analytics.Retention
    $retCautionCol = 0
    if ($null -eq $retention -and $null -ne (Get-InventoryDepthLimit $Report)) {
        [void]$retentionRows.Add(@('深さ制限のため集計なし', "構造一覧が深さ $(Get-InventoryDepthLimit $Report) までのため、保持と削除の内訳は出していません。", '', '', ''))
    }
    if ($null -ne $retention) {
        $candDesc = '削除一覧にあるファイルとシンボリックリンクです。'
        if ([int]$analytics.ReclaimFileMissing -gt 0) {
            $candDesc += "（別途、構造一覧に無い削除対象が $($analytics.ReclaimFileMissing) 件あり、サイズ不明です）"
        }
        [void]$retentionRows.Add(@('削除対象', $candDesc, [double]$retention.CandidateCount, [double]$retention.CandidateBytes, (Format-ByteSize $retention.CandidateBytes)))
        [void]$retentionRows.Add(@('基準日以降のため残す', '8 サービスの配下か、current の保護対象に限る。サービスの外にある当日ファイルは「スキャン対象外」に入ります。', [double]$retention.FreshCount, [double]$retention.FreshBytes, (Format-ByteSize $retention.FreshBytes)))
        [void]$retentionRows.Add(@('current の保護で残す古いもの', '基準日より前のファイルとリンクだけで、警告のない current のリンク先か current 自身です（リンク先ディレクトリの配下全体には基準日以降も含みます）。', [double]$retention.ProtectedOldCount, [double]$retention.ProtectedOldBytes, (Format-ByteSize $retention.ProtectedOldBytes)))
        [void]$retentionRows.Add(@('多段リンクの途中', '基準日より前で、多段 current リンクの途中にあるリンク自身だけです。最終リンク先の配下は「current の保護」に入ります。', [double]$retention.IntermediateLinkCount, [double]$retention.IntermediateLinkBytes, (Format-ByteSize $retention.IntermediateLinkBytes)))
        [void]$retentionRows.Add(@('スキャン対象外', '8つの ECS サービスの外です（基準日以降のファイルも含む）。削除対象にはなりません。', [double]$retention.OutsideCount, [double]$retention.OutsideBytes, (Format-ByteSize $retention.OutsideBytes)))
        [void]$retentionRows.Add(@('理由がレポートに無い古いもの', 'サービス配下で古いのに、削除一覧にも保護先にもありません。スクリプト本体、今回の出力ファイル、ロック、多段リンクの途中（旧形式レポート時）を含みます。それ以外はスキャン結果の確認が必要です。', [double]$retention.UnexplainedCount, [double]$retention.UnexplainedBytes, (Format-ByteSize $retention.UnexplainedBytes)))
        [void]$retentionRows.Add(@('更新日時不明', '削除基準日または更新日を日付として読めません。', [double]$retention.UnknownCount, [double]$retention.UnknownBytes, (Format-ByteSize $retention.UnknownBytes)))

        $retSumCount = [int]$retention.CandidateCount + [int]$retention.FreshCount + [int]$retention.ProtectedOldCount + [int]$retention.IntermediateLinkCount + [int]$retention.OutsideCount + [int]$retention.UnexplainedCount + [int]$retention.UnknownCount
        $retSumBytes = [int64]$retention.CandidateBytes + [int64]$retention.FreshBytes + [int64]$retention.ProtectedOldBytes + [int64]$retention.IntermediateLinkBytes + [int64]$retention.OutsideBytes + [int64]$retention.UnexplainedBytes + [int64]$retention.UnknownBytes
        $invFileLinkTotal = [int]$retention.TotalFileLinkCount
        if ($retSumCount -eq $invFileLinkTotal) {
            [void]$retentionRows.Add(@('合計（検算: 一致）', "上記区分の件数合計 ($retSumCount 件) は構造一覧のファイル・リンク総数 ($invFileLinkTotal 件) と一致します。", [double]$retSumCount, [double]$retSumBytes, (Format-ByteSize $retSumBytes)))
        }
        else {
            [void]$retentionRows.Add(@('合計（検算: 不一致）', "上記区分の件数合計 ($retSumCount 件) が構造一覧のファイル・リンク総数 ($invFileLinkTotal 件) と一致しません。", [double]$retSumCount, [double]$retSumBytes, (Format-ByteSize $retSumBytes)))
            $retCautionCol = 1
        }
    }
    [void]$inlineHeaderRows.Add($row)
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row `
        -Headers @('区分', '意味', '件数', 'サイズ(バイト)', '表示') `
        -Rows $retentionRows -NumericColumns @(3, 4) -CautionColumn $retCautionCol `
        -WrapColumnWidths @{ 2 = 54 }

    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text 'front と back の比較' -Columns $width
    $row = Write-AnalysisNoteLine -Sheet $Sheet -Row $row -Text '各層のサイズは配下 4 サービスのディレクトリサイズの合計です（front/ や front/logs/ 直下は含みません）。front と back の差は計算していません。' -Columns $width
    $tierRows = New-Object System.Collections.Generic.List[object]
    foreach ($tierRow in @($analytics.TierRows)) {
        if ($null -eq $tierRow) { continue }
        if (-not $tierRow.HasRow) {
            [void]$tierRows.Add(@([string]$tierRow.Tier, 'サービス行なし', '', '', '', '', ''))
            continue
        }
        $tierPercent = ''
        $tierReclaim = ''
        if ($tierRow.ReclaimKnown) {
            $tierReclaim = [double]$tierRow.Reclaim
            $tierPercent = Get-ReclaimPercentText -ReclaimBytes $tierRow.Reclaim -TotalBytes $tierRow.Bytes -MissingCount $tierRow.ReclaimMissing
        }
        [void]$tierRows.Add(@(
                [string]$tierRow.Tier,
                '行あり',
                [double]$tierRow.Services,
                [double]$tierRow.Present,
                [double]$tierRow.Bytes,
                $tierReclaim,
                $tierPercent
            ))
    }
    [void]$inlineHeaderRows.Add($row)
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row `
        -Headers @('層', '状態', 'サービス行', '存在するサービス', '4サービスの合計(バイト)', '4サービスの削除見込(バイト)', '見込の割合') `
        -Rows $tierRows -NumericColumns @(3, 4, 5, 6) -CautionColumn 0

    Assert-NotCancelled -ProgressState $ProgressState
    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text '経過日数（ファイルとシンボリックリンク）' -Columns $width
    $ageRows = New-Object System.Collections.Generic.List[object]
    foreach ($item in $analytics.AgeRows) {
        if ($null -eq $item) { continue }
        [void]$ageRows.Add(@(
                [string]$item.Name,
                [double]$item.FileCount,
                [double]$item.Bytes,
                (Format-ByteSize $item.Bytes),
                [double]$item.DeleteCount,
                [double]$item.DeleteBytes,
                (Format-ByteSize $item.DeleteBytes)
            ))
    }
    [void]$inlineHeaderRows.Add($row)
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row `
        -Headers @('区分', '件数', 'サイズ(バイト)', '表示', '削除対象数', '削除見込(バイト)', '表示') `
        -Rows $ageRows -NumericColumns @(2, 3, 5, 6) -CautionColumn 0

    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text 'サイズの大きいファイル（上位20件）' -Columns $width
    $fileRows = New-Object System.Collections.Generic.List[object]
    $rank = 1
    foreach ($item in $analytics.TopFiles) {
        if ($null -eq $item) { continue }
        $mark = '対象外'
        if ($item.IsDelete) { $mark = '削除対象' }
        [void]$fileRows.Add(@(
                [double]$rank,
                (ConvertTo-ExcelText $item.Path),
                [double]$item.Bytes,
                (Format-ByteSize $item.Bytes),
                (ConvertTo-ExcelText $item.Mtime),
                $mark
            ))
        $rank++
    }
    [void]$inlineHeaderRows.Add($row)
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row `
        -Headers @('順位', 'パス', 'サイズ(バイト)', '表示', '更新日時', '削除対象') `
        -Rows $fileRows -NumericColumns @(1, 3) -CautionColumn 0

    Assert-NotCancelled -ProgressState $ProgressState
    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text 'サイズの大きいディレクトリ（上位20件、配下を含む集計）' -Columns $width
    $row = Write-AnalysisNoteLine -Sheet $Sheet -Row $row -Text '親と子が両方出ることがあります。この 20 件は足さないでください。' -Columns $width
    $dirRows = New-Object System.Collections.Generic.List[object]
    $rank = 1
    foreach ($item in $analytics.TopDirs) {
        if ($null -eq $item) { continue }
        $mark = '対象外'
        if ($item.IsDelete) { $mark = '削除対象' }
        [void]$dirRows.Add(@(
                [double]$rank,
                (ConvertTo-ExcelText $item.Path),
                [double]$item.Bytes,
                (Format-ByteSize $item.Bytes),
                [double]$item.Depth,
                $mark
            ))
        $rank++
    }
    [void]$inlineHeaderRows.Add($row)
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row `
        -Headers @('順位', 'パス', '集計サイズ(バイト)', '表示', '深さ', '削除対象') `
        -Rows $dirRows -NumericColumns @(1, 3, 5) -CautionColumn 0

    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text 'ディスク' -Columns $width
    $diskRows = New-Object System.Collections.Generic.List[object]
    if ($null -ne $analytics.DfUsePercent) {
        [void]$diskRows.Add(@('削除前の使用率', ([string]$analytics.DfUsePercent + '%')))
        [void]$diskRows.Add(@('削除前の空き', (ConvertTo-ExcelText ([string]$analytics.DfAvail))))
        [void]$diskRows.Add(@('マウント', (ConvertTo-ExcelText ([string]$analytics.DfMount))))
    }
    if (-not [string]::IsNullOrEmpty([string]$analytics.DuBefore)) {
        $duBeforeVal = [string]$analytics.DuBefore
        if ($analytics.DuBeforeApproximate) { $duBeforeVal += '（一部は概算の可能性）' }
        [void]$diskRows.Add(@('削除前の du -sh -D', (ConvertTo-ExcelText $duBeforeVal)))
    }
    if ($analytics.DuAfterFailed) {
        [void]$diskRows.Add(@('削除後の du -sh -D', '取得失敗'))
    }
    elseif (-not [string]::IsNullOrEmpty([string]$analytics.DuAfter)) {
        $duAfterVal = [string]$analytics.DuAfter
        if ($analytics.DuAfterApproximate) { $duAfterVal += '（一部は概算の可能性）' }
        [void]$diskRows.Add(@('削除後の du -sh -D', (ConvertTo-ExcelText $duAfterVal)))
    }
    [void]$inlineHeaderRows.Add($row)
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row -Headers @('項目', '値') -Rows $diskRows -NumericColumns @() -CautionColumn 0

    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text '分析の限界' -Columns $width
    $limitRows = New-Object System.Collections.Generic.List[object]
    $limitDepth = Get-InventoryDepthLimit $Report
    if ($null -ne $limitDepth) {
        [void]$limitRows.Add(@('深さ制限', "構造一覧は深さ $limitDepth までです。ディレクトリサイズは配下のファイルとシンボリックリンクの見かけサイズの合計です。件数、削除見込のサイズ、ファイルの上位・経過日数は深さ $limitDepth までの行が対象で、保持と削除の内訳、削除見込の割合は出していません。削除対象一覧は全深度です。"))
    }
    if (Test-HasCustomExportOptions -Options $Options) {
        $optLines = @(Get-ExportOptionsSummaryLines -Options $Options)
        if ($optLines.Count -gt 0) {
            [void]$limitRows.Add(@('Excel出力設定', (ConvertTo-ExcelText ($optLines -join ' '))))
        }
    }
    [void]$limitRows.Add(@('サイズ', 'ファイルとシンボリックリンクの見かけバイト数です。リンク先は辿りません。ディレクトリ自身のメタデータサイズは合計に含めません。ハードリンクが複数あると、同じ実体を二重に数えることがあります。'))
    [void]$limitRows.Add(@('削除見込', '削除対象のファイルとリンク自身のサイズだけです。ディレクトリは配下の集計を足しません。削除後に空くブロック数とは一致しないことがあります。'))
    [void]$limitRows.Add(@('対象範囲', 'レポートに含まれる全件です。標本ではないため、信頼区間は付けていません。df はファイルシステム全体、du はディレクトリ使用量で、単位の出どころが違います。'))
    [void]$limitRows.Add(@('保護', '多段リンクの途中は [多段リンクの途中] に記載されたリンク自身を区分します。同セクションが無い旧形式レポートでは「理由がレポートに無い古いもの」に含まれることがあります。'))
    [void](Write-InlineTable -Sheet $Sheet -StartRow $row -Headers @('項目', '内容') -Rows $limitRows -NumericColumns @() -CautionColumn 0 `
        -MergeLastColumnTo $width -WrapColumnWidths @{ 2 = 140 })

    Set-PreferredWidths -Sheet $Sheet -ColumnCount $width -Preferred @{
        1 = 28; 2 = 56; 3 = 20; 4 = 16; 5 = 22; 6 = 20; 7 = 16
    }
    foreach ($hr in $inlineHeaderRows) {
        try {
            $Sheet.Rows.Item($hr).AutoFit() | Out-Null
            if ([double]$Sheet.Rows.Item($hr).RowHeight -lt 22.0) {
                $Sheet.Rows.Item($hr).RowHeight = 22.0
            }
        }
        catch {
            $Sheet.Rows.Item($hr).RowHeight = 22.0
        }
    }
    Set-SheetChrome -Excel $Excel -Sheet $Sheet -HeaderTitle '分析' -HeaderRows 1 -TabColor $script:ColorAccent -SkipPageSetup $skipPageSetup
}

function New-ReportWorkbook {
    param($Excel, [string[]]$Names)
    $workbook = $Excel.Workbooks.Add()
    while ($workbook.Worksheets.Count -lt $Names.Count) {
        [void]$workbook.Worksheets.Add([System.Reflection.Missing]::Value, $workbook.Worksheets.Item($workbook.Worksheets.Count))
    }
    while ($workbook.Worksheets.Count -gt $Names.Count) {
        $workbook.Worksheets.Item($workbook.Worksheets.Count).Delete()
    }
    for ($index = 0; $index -lt $Names.Count; $index++) {
        $workbook.Worksheets.Item($index + 1).Name = $Names[$index]
    }
    try {
        $normal = $workbook.Styles.Item('Normal')
        $normal.Font.Name = $script:FontName
        $normal.Font.Size = 10
        $normal.Font.Color = $script:ColorText
    }
    catch {
    }
    return $workbook
}

function Get-ExcelProcessIds {
    $ids = @{}
    foreach ($process in @(Get-Process -Name excel -ErrorAction SilentlyContinue)) {
        $ids[[int]$process.Id] = $true
    }
    return $ids
}

function Close-ExcelInstance {
    param(
        $Excel,
        $Workbook,
        [bool]$Spawned,
        [int[]]$SpawnedIds,
        $PreviousAlerts,
        $PreviousScreenUpdating,
        $PreviousCalculation = $null,
        [hashtable]$SpawnedStartTimes = $null
    )
    if ($null -ne $Excel -and (-not $Spawned) -and $null -ne $PreviousCalculation) {
        try { $Excel.Calculation = $PreviousCalculation } catch {}
    }
    if ($null -ne $Workbook) {
        try { $Workbook.Close($false) } catch {}
    }
    if ($null -ne $Excel) {
        if ($Spawned) {
            try { $Excel.Quit() } catch {}
        }
        else {
            try { $Excel.DisplayAlerts = $PreviousAlerts } catch {}
            try { $Excel.ScreenUpdating = $PreviousScreenUpdating } catch {}
        }
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Excel) } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if ($Spawned -and $null -ne $SpawnedIds -and $SpawnedIds.Count -gt 0) {
        foreach ($id in $SpawnedIds) {
            $process = Get-Process -Id $id -ErrorAction SilentlyContinue
            if ($null -eq $process) { continue }
            if ($process.ProcessName -ne 'EXCEL') { continue }
            if ($null -eq $SpawnedStartTimes -or -not $SpawnedStartTimes.ContainsKey($id)) { continue }
            try { $sameProc = ($process.StartTime -eq $SpawnedStartTimes[$id]) } catch { $sameProc = $false }
            if (-not $sameProc) { continue }
            if (-not $process.HasExited) {
                try { [void]$process.WaitForExit(400) } catch {}
            }
            if (-not $process.HasExited) {
                Stop-Process -Id $id -Force -ErrorAction SilentlyContinue
            }
        }
    }
}

function Export-CleanupReportToExcel {
    param(
        [string]$InputFile,
        [string]$OutputFile,
        $Options = $null,
        $ProgressState = $null
    )
    Set-StrictMode -Version 2.0
    $ErrorActionPreference = 'Stop'
    if ($null -eq $Options) {
        $Options = New-ExportOptions
    }
    if ([string]::IsNullOrWhiteSpace($InputFile)) {
        throw '入力ファイルを指定してください。'
    }
    if (-not (Test-Path -LiteralPath $InputFile -PathType Leaf)) {
        throw "入力ファイルが見つかりません: $InputFile"
    }
    $selectedDefs = New-Object System.Collections.Generic.List[object]
    foreach ($def in (Get-ExportSheetCatalog)) {
        if ([bool]$Options.IncludeSheets[$def.Key]) {
            [void]$selectedDefs.Add($def)
        }
    }
    if ($selectedDefs.Count -eq 0) {
        throw '出力するシートを1つ以上選択してください。'
    }
    $inputFull = Resolve-ReportFilePath $InputFile
    if ([string]::IsNullOrWhiteSpace($OutputFile)) {
        $directory = [System.IO.Path]::GetDirectoryName($inputFull)
        $baseName = [System.IO.Path]::GetFileNameWithoutExtension($inputFull)
        $OutputFile = Join-Path $directory ($baseName + '.xlsx')
    }
    $outputFull = Resolve-ReportFilePath $OutputFile
    if (Test-Path -LiteralPath $outputFull -PathType Container) {
        throw "出力先がフォルダです。xlsx ファイル名まで指定してください: $outputFull"
    }
    if ($outputFull -eq $inputFull) {
        throw '出力ファイルが入力ファイルと同じです。別のパスを指定してください。'
    }
    $outputDirectory = [System.IO.Path]::GetDirectoryName($outputFull)
    [void][System.IO.Directory]::CreateDirectory($outputDirectory)

    Assert-NotCancelled -ProgressState $ProgressState
    $modeText = '高速処理 (C#) を使用'
    if (-not $script:ReportFastCompiled) {
        $modeText = '高速処理を使えないため PowerShell だけで処理 (大きなレポートは時間がかかります)'
    }
    Write-ConvertProgress -Message "入力ファイルを読み込んでいます: $inputFull ($modeText)" -Percent 1 -ProgressState $ProgressState

    $skipInventory = [bool](
        $Options.SkipAnalytics -and
        (-not [bool]$Options.IncludeSheets['Tree']) -and
        (-not [bool]$Options.IncludeSheets['DeleteFiles']) -and
        (-not [bool]$Options.IncludeSheets['DeleteDirs'])
    )
    $sharedInventoryIndex = $null
    $indexParams = @{}
    if ($Options.IncludeSheets['DeleteFiles'] -or $Options.IncludeSheets['DeleteDirs']) {
        $indexParams.InventoryIndex = [ref]$sharedInventoryIndex
    }
    $parseEndPercent = 18
    # ファイル全体を文字列にせず 1 行ずつ読む (大きなレポートでもメモリを抑える)
    $report = ConvertFrom-CleanupReportText -Path $inputFull -ShowProgress `
        -SkipAnalytics:([bool]$Options.SkipAnalytics) `
        -SkipInventoryEntries:$skipInventory @indexParams `
        -ProgressState $ProgressState -ProgressStartPercent 2 -ProgressEndPercent $parseEndPercent

    $treeCountForSheet = 0
    if ([bool]$Options.IncludeSheets['Tree']) {
        $countFast = $script:ReportFast
        if ($countFast.Name -eq 'CleanupReportFastV1' -and $report.InventoryEntries.Count -gt 0) {
            foreach ($eItem in $report.InventoryEntries) {
                if ($null -ne $eItem) {
                    if ($eItem.GetType().Name -ne 'CleanupInventoryEntryV1') { $countFast = [CleanupReportFastPs] }
                    break
                }
            }
        }
        $treeCountForSheet = [int]$countFast::CountTreeRows($report.InventoryEntries, [int]$Options.TreeMaxDepth, [bool]$Options.TreeDirsOnly)
    }
    Write-ConvertProgress -Message ('レポート解析が完了しました。(構造 {0} 行 / 削除ファイル {1} 件 / 削除ディレクトリ {2} 件)' -f $report.InventoryEntries.Count, $report.DeleteFiles.Count, $report.DeleteDirs.Count) -Percent $parseEndPercent -ProgressState $ProgressState

    $excelMaxRows = 1048000
    if ([bool]$Options.IncludeSheets['Tree'] -and $treeCountForSheet -gt $excelMaxRows) {
        throw "ディレクトリ構造シートの行数が Excel の上限を超えています ($treeCountForSheet 行)。最大深さを制限するか、ディレクトリ構造シートをスキップしてください。"
    }
    if ([bool]$Options.IncludeSheets['DeleteFiles'] -and $report.DeleteFiles.Count -gt $excelMaxRows) {
        throw "削除対象ファイルシートの行数が Excel の上限を超えています ($($report.DeleteFiles.Count) 行)。該当シートをスキップしてください。"
    }
    if ([bool]$Options.IncludeSheets['DeleteDirs'] -and $report.DeleteDirs.Count -gt $excelMaxRows) {
        throw "削除対象ディレクトリシートの行数が Excel の上限を超えています ($($report.DeleteDirs.Count) 行)。該当シートをスキップしてください。"
    }
    if ([bool]$Options.IncludeSheets['Result'] -and ($report.DeleteIssues.Count + 12) -gt $excelMaxRows) {
        throw "削除結果シートの行数が Excel の上限を超えています ($($report.DeleteIssues.Count + 12) 行)。該当シートをスキップしてください。"
    }

    # 各シートの処理量に応じて進捗配分を算出 (22%〜95% を各シートに割り当て)
    $pageWeight = $(if ([bool]$Options.SkipPageSetup) { 0.4 } else { 2.0 })
    $sheetWeights = New-Object System.Collections.Generic.List[double]
    $weightTotal = 0.0
    foreach ($def in $selectedDefs) {
        $w = $pageWeight + 0.5
        switch ($def.Key) {
            'Overview' { $w += 0.6 }
            'Analysis' { $w += 1.0 }
            'Services' { $w += 0.5 }
            'Tree' { $w += ($treeCountForSheet * 0.0012) }
            'Disk' { $w += ($report.DiskBefore.Count + $report.DiskAfter.Count) * 0.0005 }
            'DeleteFiles' { $w += ($report.DeleteFiles.Count * 0.0009) }
            'DeleteDirs' { $w += ($report.DeleteDirs.Count * 0.0009) }
            'CurrentLinks' { $w += ($report.CurrentLinks.Count * 0.0005) }
            'Result' { $w += 0.3 + ($report.DeleteIssues.Count * 0.0009) }
        }
        [void]$sheetWeights.Add($w)
        $weightTotal += $w
    }
    if ($weightTotal -le 0.0) { $weightTotal = 1.0 }

    $before = Get-ExcelProcessIds
    $excel = $null
    $workbook = $null
    $spawned = $false
    $spawnedIds = @()
    $spawnedStartTimes = @{}
    $previousAlerts = $true
    $previousScreen = $true
    $previousCalculation = $null
    $calculationChanged = $false
    $printCommunicationOff = $false
    $tempOutputFull = ''
    $script:CellWriteFallbackCount = 0
    $script:CellWriteFallbackMessage = ''
    try {
        Assert-NotCancelled -ProgressState $ProgressState
        Write-ConvertProgress -Message 'Excel を起動しています...' -Percent 20 -ProgressState $ProgressState
        $excel = New-Object -ComObject Excel.Application
        $exactPid = 0
        if ($script:ReportFastCompiled) {
            try {
                $hwnd = [int64]$excel.Hwnd
                if ($hwnd -ne 0) {
                    $exactPid = [int]$script:ReportFast::GetWindowProcessId($hwnd)
                }
            }
            catch {
                $exactPid = 0
            }
        }
        if ($exactPid -gt 0) {
            if (-not $before.ContainsKey($exactPid)) {
                $spawnedIds = @($exactPid)
                $spawned = $true
            }
        }
        else {
            # PID を特定できないとき、同時に起動した別の Excel は強制終了しない。
            $spawned = ($before.Count -eq 0 -and $excel.Workbooks.Count -eq 0)
        }
        foreach ($sid in $spawnedIds) {
            $sp = Get-Process -Id $sid -ErrorAction SilentlyContinue
            if ($null -ne $sp -and $sp.ProcessName -eq 'EXCEL') {
                try { $spawnedStartTimes[$sid] = $sp.StartTime } catch {}
            }
        }
        $previousAlerts = $excel.DisplayAlerts
        $previousScreen = $excel.ScreenUpdating
        $excel.DisplayAlerts = $false
        $excel.ScreenUpdating = $false
        if ($spawned) {
            $excel.Visible = $false
            try { $excel.AskToUpdateLinks = $false } catch {}
            try { $excel.EnableEvents = $false } catch {}
        }

        Assert-NotCancelled -ProgressState $ProgressState
        $names = @($selectedDefs | ForEach-Object { $_.Name })
        Write-ConvertProgress -Message ('ブックを作成しています... (出力シート: {0} 件)' -f $names.Count) -Percent 22 -ProgressState $ProgressState
        $workbook = New-ReportWorkbook -Excel $excel -Names $names
        # ブック作成直後に自動再計算を止め、シート書き込み中の不要な再計算を抑える (保存前に復元する)
        try {
            $previousCalculation = $excel.Calculation
            $excel.Calculation = -4135
            $calculationChanged = $true
        }
        catch {
            $previousCalculation = $null
            $calculationChanged = $false
        }
        # 印刷設定はプロパティごとにプリンタと通信して遅い。まとめて最後に反映する (Excel 2010 以降)
        if (-not [bool]$Options.SkipPageSetup) {
            try {
                $excel.PrintCommunication = $false
                $printCommunicationOff = $true
            }
            catch {
                $printCommunicationOff = $false
            }
        }

        $sheetRangeStart = 23.0
        $sheetRangeSpan = 72.0
        $cumWeight = 0.0
        $sheetIndex = 0
        $sheetTotal = $selectedDefs.Count
        foreach ($def in $selectedDefs) {
            Assert-NotCancelled -ProgressState $ProgressState
            $w = $sheetWeights[$sheetIndex]
            $startPct = [int][Math]::Round($sheetRangeStart + ($sheetRangeSpan * ($cumWeight / $weightTotal)))
            $endPct = [int][Math]::Round($sheetRangeStart + ($sheetRangeSpan * (($cumWeight + $w) / $weightTotal)))
            $sheetIndex++
            $sheetLabel = 'シート作成 ({0}/{1}): {2}' -f $sheetIndex, $sheetTotal, $def.Name
            Write-ConvertProgress -Message $sheetLabel -Percent $startPct -ProgressState $ProgressState

            $capturedStart = $startPct
            $capturedSpan = [Math]::Max(0, $endPct - $startPct)
            $capturedLabel = $sheetLabel
            $capturedState = $ProgressState
            $rowProgressCb = {
                param($DoneRows, $TotalRows)
                if ($TotalRows -gt 0 -and $null -ne $capturedState) {
                    $ratio = [double]$DoneRows / [double]$TotalRows
                    $pct = $capturedStart + [int][Math]::Floor($capturedSpan * $ratio * 0.85)
                    $capturedState['Percent'] = [Math]::Min(99, [Math]::Max($capturedStart, $pct))
                    if ($TotalRows -gt 500) {
                        $capturedState['Status'] = ('{0} ({1} / {2} 行)' -f $capturedLabel, $DoneRows.ToString('#,##0'), $TotalRows.ToString('#,##0'))
                    }
                }
            }.GetNewClosure()

            $sheetObj = $workbook.Worksheets.Item($def.Name)
            switch ($def.Key) {
                'Overview' {
                    Write-OverviewSheet -Excel $excel -Sheet $sheetObj -Report $report -Options $Options
                }
                'Analysis' {
                    Write-AnalysisSheet -Excel $excel -Sheet $sheetObj -Report $report -Options $Options -ProgressState $ProgressState
                }
                'Services' {
                    Write-ServiceSheet -Excel $excel -Sheet $sheetObj -Report $report -Options $Options -ProgressState $ProgressState -ProgressCallback $rowProgressCb
                }
                'Tree' {
                    Write-TreeSheet -Excel $excel -Sheet $sheetObj -Report $report -Options $Options -ProgressState $ProgressState -ProgressCallback $rowProgressCb
                }
                'Disk' {
                    Write-DiskSheet -Excel $excel -Sheet $sheetObj -Report $report -Options $Options -ProgressState $ProgressState -ProgressCallback $rowProgressCb
                }
                'DeleteFiles' {
                    Write-TargetSheet -Excel $excel -Sheet $sheetObj -Report $report `
                        -Paths $report.DeleteFiles -DirectorySize $false -EmptyText '削除対象ファイルはありません。' `
                        -TabColor $script:ColorAccent -PrintTitle '削除対象ファイル' `
                        -Options $Options -ProgressState $ProgressState -ProgressCallback $rowProgressCb `
                        -InventoryIndex $sharedInventoryIndex
                }
                'DeleteDirs' {
                    Write-TargetSheet -Excel $excel -Sheet $sheetObj -Report $report `
                        -Paths $report.DeleteDirs -DirectorySize $true -EmptyText '削除対象ディレクトリはありません。' `
                        -TabColor $script:ColorTabMuted -PrintTitle '削除対象ディレクトリ' `
                        -Options $Options -ProgressState $ProgressState -ProgressCallback $rowProgressCb `
                        -InventoryIndex $sharedInventoryIndex
                }
                'CurrentLinks' {
                    Write-LinkSheet -Excel $excel -Sheet $sheetObj -Report $report -Options $Options -ProgressState $ProgressState -ProgressCallback $rowProgressCb
                }
                'Result' {
                    Write-ResultSheet -Excel $excel -Sheet $sheetObj -Report $report -Options $Options -ProgressState $ProgressState -ProgressCallback $rowProgressCb
                }
            }
            $cumWeight += $w
        }

        Assert-NotCancelled -ProgressState $ProgressState
        if ($script:CellWriteFallbackCount -gt 0) {
            Write-ConvertProgress -Message ('[注意] 表の一括書き込みが {0} 回失敗し、1 セルずつの書き込みに切り替えました (遅くなります): {1}' -f $script:CellWriteFallbackCount, $script:CellWriteFallbackMessage) -ProgressState $ProgressState
        }
        if ($printCommunicationOff) {
            Write-ConvertProgress -Message '印刷設定を反映しています...' -Percent 95 -ProgressState $ProgressState
            try { $excel.PrintCommunication = $true } catch {}
            $printCommunicationOff = $false
        }
        if ($calculationChanged -and $null -ne $previousCalculation) {
            try { $excel.Calculation = $previousCalculation } catch {}
            $calculationChanged = $false
        }
        try {
            $workbook.BuiltinDocumentProperties.Item('Title').Value = 'ログクリーンアップ レポート'
            $workbook.BuiltinDocumentProperties.Item('Subject').Value = 'ディレクトリ構造・サイズ・ECSサービス'
        }
        catch {
        }
        if ([bool]$Options.IncludeSheets['Overview']) {
            $workbook.Worksheets.Item('概要').Activate() | Out-Null
        }
        else {
            $workbook.Worksheets.Item(1).Activate() | Out-Null
        }
        Write-ConvertProgress -Message "ファイルを保存しています: $outputFull" -Percent 96 -ProgressState $ProgressState
        # 保存失敗時に既存ファイルを消さないよう、一時ファイルへ保存してから差し替える
        $tempOutputFull = Join-Path $outputDirectory ('_cleanup_tmp_' + [guid]::NewGuid().ToString('N').Substring(0, 12) + '.xlsx')
        $workbook.SaveAs($tempOutputFull, 51)
        $workbook.Close($false)
        $workbook = $null
        Assert-NotCancelled -ProgressState $ProgressState
        if ([System.IO.File]::Exists($outputFull)) {
            # PowerShell の $null は空文字に変換されるため、バックアップなしを明示する。
            try {
                [System.IO.File]::Replace($tempOutputFull, $outputFull, [NullString]::Value)
            }
            catch [System.UnauthorizedAccessException] {
                # ACL の再設定が許可されない場合も、所有者・グループ・アクセス権が
                # 既に一致する場合に限り、メタデータの結合を必須にせず置換する。
                $existingAcl = (Get-Acl -LiteralPath $outputFull -ErrorAction Stop).Sddl
                $tempAcl = (Get-Acl -LiteralPath $tempOutputFull -ErrorAction Stop).Sddl
                if ([string]::IsNullOrEmpty($existingAcl) -or $existingAcl -cne $tempAcl) { throw }
                [System.IO.File]::Replace($tempOutputFull, $outputFull, [NullString]::Value, $true)
            }
        }
        else {
            [System.IO.File]::Move($tempOutputFull, $outputFull)
        }
        $tempOutputFull = ''
        Write-ConvertProgress -Message "Excelブックの出力が完了しました: $outputFull" -Percent 100 -ProgressState $ProgressState
    }
    catch [System.OperationCanceledException] {
        throw
    }
    catch {
        throw "Excelファイルの作成に失敗しました: $($_.Exception.Message)"
    }
    finally {
        # 途中で止まっても、既存の Excel の印刷通信・再計算設定を無効のまま残さない
        if ($printCommunicationOff -and $null -ne $excel) {
            try { $excel.PrintCommunication = $true } catch {}
        }
        $restoreCalc = $(if ($calculationChanged) { $previousCalculation } else { $null })
        Close-ExcelInstance -Excel $excel -Workbook $workbook -Spawned $spawned -SpawnedIds $spawnedIds `
            -PreviousAlerts $previousAlerts -PreviousScreenUpdating $previousScreen `
            -PreviousCalculation $restoreCalc -SpawnedStartTimes $spawnedStartTimes
        if (-not [string]::IsNullOrEmpty($tempOutputFull) -and (Test-Path -LiteralPath $tempOutputFull -PathType Leaf)) {
            try { Remove-Item -LiteralPath $tempOutputFull -Force -ErrorAction SilentlyContinue } catch {}
        }
    }
    return $outputFull
}

function Read-CleanupReportInputFile {
    Add-Type -AssemblyName System.Windows.Forms
    $apartment = [System.Threading.Thread]::CurrentThread.GetApartmentState()
    if ($apartment -ne [System.Threading.ApartmentState]::STA) {
        throw 'ファイル選択ダイアログを開けません。Convert-CleanupReportToExcel.bat をダブルクリックして起動してください。'
    }
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title = 'ログクリーンアップのレポートを選択'
    $dialog.Filter = 'テキスト (*.txt)|*.txt|すべてのファイル (*.*)|*.*'
    $dialog.FilterIndex = 1
    $dialog.CheckFileExists = $true
    $dialog.Multiselect = $false
    if (-not [string]::IsNullOrWhiteSpace($script:ConverterRoot) -and (Test-Path -LiteralPath $script:ConverterRoot)) {
        $dialog.InitialDirectory = $script:ConverterRoot
    }
    $owner = New-Object System.Windows.Forms.Form
    $owner.TopMost = $true
    $owner.ShowInTaskbar = $false
    try {
        $status = $dialog.ShowDialog($owner)
        if ($status -ne [System.Windows.Forms.DialogResult]::OK) {
            return $null
        }
        return [string]$dialog.FileName
    }
    finally {
        $owner.Dispose()
        $dialog.Dispose()
    }
}

function Format-ElapsedClock {
    param([TimeSpan]$Elapsed)
    if ($Elapsed.TotalHours -ge 1) {
        return ('{0:00}:{1:00}:{2:00}' -f [int][Math]::Floor($Elapsed.TotalHours), $Elapsed.Minutes, $Elapsed.Seconds)
    }
    return ('{0:00}:{1:00}' -f [int][Math]::Floor($Elapsed.TotalMinutes), $Elapsed.Seconds)
}

function New-CleanupReportDialog {
    param(
        [string]$InitialInputFile = '',
        [string]$InitialOutputFile = '',
        $InitialOptions = $null,
        [bool]$SuppressMessageBoxes = $false
    )
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    try {
        [System.Windows.Forms.Application]::EnableVisualStyles()
    }
    catch {
    }
    if ($null -eq $InitialOptions) {
        $InitialOptions = New-ExportOptions
    }

    # すべてのコントロール・状態・ヘルパーを単一の共有ハッシュテーブル $d に格納し、
    # GetNewClosure() による PowerShell 5.1 イベントハンドラのスコープ分離を安全に保つ。
    $d = @{
        ConverterRoot        = $script:ConverterRoot
        ConverterScriptPath  = $script:ConverterScriptPath
        Navy                 = [System.Drawing.Color]::FromArgb(0x1A, 0x2B, 0x4C)
        TextColor            = [System.Drawing.Color]::FromArgb(0x33, 0x33, 0x33)
        MutedText            = [System.Drawing.Color]::FromArgb(0x5C, 0x65, 0x70)
        WarnColor            = [System.Drawing.Color]::FromArgb(0x80, 0x00, 0x20)
        AmberColor           = [System.Drawing.Color]::FromArgb(0x8A, 0x4B, 0x08)
        BgColor              = [System.Drawing.Color]::FromArgb(0xF7, 0xF8, 0xFA)
        CardBg               = [System.Drawing.Color]::White
        NormalBannerBg       = [System.Drawing.Color]::FromArgb(0xEE, 0xF2, 0xF7)
        WarnBannerBg         = [System.Drawing.Color]::FromArgb(0xFD, 0xF6, 0xE7)
        HeavyBannerBg        = [System.Drawing.Color]::FromArgb(0xFD, 0xF2, 0xF4)
        BaseFont             = New-Object System.Drawing.Font ('Meiryo UI', 9.0, [System.Drawing.FontStyle]::Regular)
        BoldFont             = New-Object System.Drawing.Font ('Meiryo UI', 9.0, [System.Drawing.FontStyle]::Bold)
        SmallFont            = New-Object System.Drawing.Font ('Meiryo UI', 8.2, [System.Drawing.FontStyle]::Regular)
        TitleFont            = New-Object System.Drawing.Font ('Meiryo UI', 12.5, [System.Drawing.FontStyle]::Bold)
        BigEstFont           = New-Object System.Drawing.Font ('Meiryo UI', 12.0, [System.Drawing.FontStyle]::Bold)
        PctFont              = New-Object System.Drawing.Font ('Meiryo UI', 10.5, [System.Drawing.FontStyle]::Bold)
        State                = @{
            SuppressEvents       = $false
            SuppressMessageBoxes = $SuppressMessageBoxes
            Preview              = $null
            LastEstimate         = $null
            IsRunning            = $false
            IsScanning           = $false
            IsClosing            = $false
            ScanSeq              = 0
            OutputEditedManually = (-not [string]::IsNullOrWhiteSpace($InitialOutputFile))
            LastWrittenFile      = ''
            AnySucceeded         = $false
            ExportSyncState      = $null
            ExportPowerShell     = $null
            ExportRunspace       = $null
            ExportAsync          = $null
            ExportStopwatch      = $null
            ExportEstSeconds     = 0.0
            ScanSyncState        = $null
            ScanPowerShell       = $null
            ScanRunspace         = $null
            ScanAsync            = $null
            ScanActiveSeq        = 0
            ScanTargetPath       = ''
        }
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'ログクリーンアップ レポート Excel変換'
    $form.Font = $d.BaseFont
    $form.ForeColor = $d.TextColor
    $form.BackColor = $d.BgColor
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::Sizable
    $form.MaximizeBox = $true
    $form.MinimizeBox = $true
    $form.AllowDrop = $true
    $workArea = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $initWidth = [Math]::Min(880, [Math]::Max(760, $workArea.Width - 40))
    $initHeight = [Math]::Min(755, [Math]::Max(560, $workArea.Height - 40))
    $form.ClientSize = New-Object System.Drawing.Size ($initWidth, $initHeight)
    $form.MinimumSize = New-Object System.Drawing.Size (780, [Math]::Min(580, $workArea.Height - 20))
    $d.Form = $form

    # --- ヘッダーバー ---
    $headerPanel = New-Object System.Windows.Forms.Panel
    $headerPanel.Dock = [System.Windows.Forms.DockStyle]::Top
    $headerPanel.Height = 54
    $headerPanel.BackColor = $d.Navy
    $form.Controls.Add($headerPanel)

    $lblHeaderTitle = New-Object System.Windows.Forms.Label
    $lblHeaderTitle.Text = 'ログクリーンアップ レポート Excel変換'
    $lblHeaderTitle.Font = $d.TitleFont
    $lblHeaderTitle.ForeColor = [System.Drawing.Color]::White
    $lblHeaderTitle.AutoSize = $true
    $lblHeaderTitle.Location = New-Object System.Drawing.Point (14, 7)
    $headerPanel.Controls.Add($lblHeaderTitle)

    $lblHeaderSub = New-Object System.Windows.Forms.Label
    $lblHeaderSub.Text = '対象ファイル・階層深さ・出力シート・スキップ工程を設定し、処理時間予定を確認してから Excel を作成します。'
    $lblHeaderSub.Font = $d.SmallFont
    $lblHeaderSub.ForeColor = [System.Drawing.Color]::FromArgb(0xD8, 0xE0, 0xEC)
    $lblHeaderSub.AutoSize = $true
    $lblHeaderSub.Location = New-Object System.Drawing.Point (15, 32)
    $headerPanel.Controls.Add($lblHeaderSub)

    # --- 下部ボタンバー ---
    $bottomPanel = New-Object System.Windows.Forms.Panel
    $bottomPanel.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $bottomPanel.Height = 48
    $bottomPanel.BackColor = [System.Drawing.Color]::FromArgb(0xEE, 0xF0, 0xF4)
    $form.Controls.Add($bottomPanel)

    $btnOpenExcel = New-Object System.Windows.Forms.Button
    $btnOpenExcel.Text = 'Excelを開く'
    $btnOpenExcel.Size = New-Object System.Drawing.Size (104, 30)
    $btnOpenExcel.Location = New-Object System.Drawing.Point (14, 9)
    $btnOpenExcel.Enabled = $false
    $btnOpenExcel.BackColor = $d.CardBg
    $bottomPanel.Controls.Add($btnOpenExcel)
    $d.BtnOpenExcel = $btnOpenExcel

    $btnOpenFolder = New-Object System.Windows.Forms.Button
    $btnOpenFolder.Text = 'フォルダを開く'
    $btnOpenFolder.Size = New-Object System.Drawing.Size (114, 30)
    $btnOpenFolder.Location = New-Object System.Drawing.Point (126, 9)
    $btnOpenFolder.Enabled = $false
    $btnOpenFolder.BackColor = $d.CardBg
    $bottomPanel.Controls.Add($btnOpenFolder)
    $d.BtnOpenFolder = $btnOpenFolder

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Text = '閉じる'
    $btnClose.Size = New-Object System.Drawing.Size (88, 30)
    $btnClose.Location = New-Object System.Drawing.Point (($initWidth - 102), 9)
    $btnClose.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnClose.BackColor = $d.CardBg
    $bottomPanel.Controls.Add($btnClose)
    $d.BtnClose = $btnClose

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = '中止'
    $btnCancel.Size = New-Object System.Drawing.Size (88, 30)
    $btnCancel.Location = New-Object System.Drawing.Point (($initWidth - 198), 9)
    $btnCancel.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnCancel.Enabled = $false
    $btnCancel.BackColor = $d.CardBg
    $bottomPanel.Controls.Add($btnCancel)
    $d.BtnCancel = $btnCancel

    $btnStart = New-Object System.Windows.Forms.Button
    $btnStart.Text = 'Excel作成開始'
    $btnStart.Font = $d.BoldFont
    $btnStart.Size = New-Object System.Drawing.Size (136, 30)
    $btnStart.Location = New-Object System.Drawing.Point (($initWidth - 342), 9)
    $btnStart.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnStart.BackColor = $d.Navy
    $btnStart.ForeColor = [System.Drawing.Color]::White
    $btnStart.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnStart.FlatAppearance.BorderSize = 0
    $btnStart.Enabled = $false
    $bottomPanel.Controls.Add($btnStart)
    $d.BtnStart = $btnStart

    # --- スクロール可能な中央コンテンツパネル ---
    $bodyPanel = New-Object System.Windows.Forms.Panel
    $bodyPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $bodyPanel.AutoScroll = $true
    $bodyPanel.BackColor = $d.BgColor
    $form.Controls.Add($bodyPanel)
    $bodyPanel.BringToFront()

    $contentW = 836

    # --- 1. ファイル設定 ---
    $grpFiles = New-Object System.Windows.Forms.GroupBox
    $grpFiles.Text = '1. レポートファイル・出力先'
    $grpFiles.Font = $d.BoldFont
    $grpFiles.Location = New-Object System.Drawing.Point (12, 8)
    $grpFiles.Size = New-Object System.Drawing.Size ($contentW, 108)
    $grpFiles.BackColor = $d.CardBg
    $bodyPanel.Controls.Add($grpFiles)
    $d.GrpFiles = $grpFiles

    $lblInput = New-Object System.Windows.Forms.Label
    $lblInput.Text = '入力レポート (.txt):'
    $lblInput.Font = $d.BaseFont
    $lblInput.Location = New-Object System.Drawing.Point (12, 24)
    $lblInput.Size = New-Object System.Drawing.Size (126, 20)
    $grpFiles.Controls.Add($lblInput)

    $txtInput = New-Object System.Windows.Forms.TextBox
    $txtInput.Font = $d.BaseFont
    $txtInput.Location = New-Object System.Drawing.Point (142, 21)
    $txtInput.Size = New-Object System.Drawing.Size (522, 23)
    $grpFiles.Controls.Add($txtInput)
    $d.TxtInput = $txtInput

    $btnBrowseInput = New-Object System.Windows.Forms.Button
    $btnBrowseInput.Text = '参照...'
    $btnBrowseInput.Font = $d.BaseFont
    $btnBrowseInput.Location = New-Object System.Drawing.Point (672, 20)
    $btnBrowseInput.Size = New-Object System.Drawing.Size (74, 25)
    $grpFiles.Controls.Add($btnBrowseInput)

    $btnReload = New-Object System.Windows.Forms.Button
    $btnReload.Text = '再読込'
    $btnReload.Font = $d.BaseFont
    $btnReload.Location = New-Object System.Drawing.Point (752, 20)
    $btnReload.Size = New-Object System.Drawing.Size (72, 25)
    $grpFiles.Controls.Add($btnReload)

    $lblOutput = New-Object System.Windows.Forms.Label
    $lblOutput.Text = '出力先 (.xlsx):'
    $lblOutput.Font = $d.BaseFont
    $lblOutput.Location = New-Object System.Drawing.Point (12, 54)
    $lblOutput.Size = New-Object System.Drawing.Size (126, 20)
    $grpFiles.Controls.Add($lblOutput)

    $txtOutput = New-Object System.Windows.Forms.TextBox
    $txtOutput.Font = $d.BaseFont
    $txtOutput.Location = New-Object System.Drawing.Point (142, 51)
    $txtOutput.Size = New-Object System.Drawing.Size (522, 23)
    $grpFiles.Controls.Add($txtOutput)
    $d.TxtOutput = $txtOutput

    $btnBrowseOutput = New-Object System.Windows.Forms.Button
    $btnBrowseOutput.Text = '参照...'
    $btnBrowseOutput.Font = $d.BaseFont
    $btnBrowseOutput.Location = New-Object System.Drawing.Point (672, 50)
    $btnBrowseOutput.Size = New-Object System.Drawing.Size (74, 25)
    $grpFiles.Controls.Add($btnBrowseOutput)

    $lblFileSummary = New-Object System.Windows.Forms.Label
    $lblFileSummary.Text = 'レポート (.txt) を「参照...」で選択するか、この画面へドラッグ＆ドロップしてください。'
    $lblFileSummary.Font = $d.SmallFont
    $lblFileSummary.ForeColor = $d.MutedText
    $lblFileSummary.Location = New-Object System.Drawing.Point (14, 80)
    $lblFileSummary.Size = New-Object System.Drawing.Size (810, 22)
    $grpFiles.Controls.Add($lblFileSummary)
    $d.LblFileSummary = $lblFileSummary

    # --- 2A. 出力するシートの選択 (左カラム) ---
    $grpSheets = New-Object System.Windows.Forms.GroupBox
    $grpSheets.Text = '2. 出力する内容（シート選択）'
    $grpSheets.Font = $d.BoldFont
    $grpSheets.Location = New-Object System.Drawing.Point (12, 122)
    $grpSheets.Size = New-Object System.Drawing.Size (408, 290)
    $grpSheets.BackColor = $d.CardBg
    $bodyPanel.Controls.Add($grpSheets)
    $d.GrpSheets = $grpSheets

    $btnSelectAllSheets = New-Object System.Windows.Forms.Button
    $btnSelectAllSheets.Text = 'すべて選択'
    $btnSelectAllSheets.Font = $d.SmallFont
    $btnSelectAllSheets.Location = New-Object System.Drawing.Point (12, 22)
    $btnSelectAllSheets.Size = New-Object System.Drawing.Size (84, 24)
    $grpSheets.Controls.Add($btnSelectAllSheets)

    $btnSelectMinimalSheets = New-Object System.Windows.Forms.Button
    $btnSelectMinimalSheets.Text = '最小構成'
    $btnSelectMinimalSheets.Font = $d.SmallFont
    $btnSelectMinimalSheets.Location = New-Object System.Drawing.Point (102, 22)
    $btnSelectMinimalSheets.Size = New-Object System.Drawing.Size (82, 24)
    $grpSheets.Controls.Add($btnSelectMinimalSheets)

    $btnClearAllSheets = New-Object System.Windows.Forms.Button
    $btnClearAllSheets.Text = 'すべて解除'
    $btnClearAllSheets.Font = $d.SmallFont
    $btnClearAllSheets.Location = New-Object System.Drawing.Point (190, 22)
    $btnClearAllSheets.Size = New-Object System.Drawing.Size (84, 24)
    $grpSheets.Controls.Add($btnClearAllSheets)

    $sheetCheckBoxes = [ordered]@{}
    $sheetY = 53
    foreach ($def in (Get-ExportSheetCatalog)) {
        $chk = New-Object System.Windows.Forms.CheckBox
        $chk.Text = $def.Name
        $chk.Font = $d.BaseFont
        $chk.Checked = [bool]$InitialOptions.IncludeSheets[$def.Key]
        $chk.Location = New-Object System.Drawing.Point (14, $sheetY)
        $chk.Size = New-Object System.Drawing.Size (384, 22)
        $chk.Tag = $def.Key
        $grpSheets.Controls.Add($chk)
        $sheetCheckBoxes[$def.Key] = $chk
        $sheetY += 25
    }
    $d.SheetCheckBoxes = $sheetCheckBoxes

    # --- 2B. ディレクトリ構造の階層設定 (右上カラム) ---
    $grpDepth = New-Object System.Windows.Forms.GroupBox
    $grpDepth.Text = '3. 階層の深さ設定（ディレクトリ構造シート）'
    $grpDepth.Font = $d.BoldFont
    $grpDepth.Location = New-Object System.Drawing.Point (428, 122)
    $grpDepth.Size = New-Object System.Drawing.Size (420, 122)
    $grpDepth.BackColor = $d.CardBg
    $bodyPanel.Controls.Add($grpDepth)
    $d.GrpDepth = $grpDepth

    $rbDepthUnlimited = New-Object System.Windows.Forms.RadioButton
    $rbDepthUnlimited.Text = '無制限（全階層）'
    $rbDepthUnlimited.Font = $d.BaseFont
    $rbDepthUnlimited.Location = New-Object System.Drawing.Point (14, 22)
    $rbDepthUnlimited.Size = New-Object System.Drawing.Size (142, 22)
    $rbDepthUnlimited.Checked = ([int]$InitialOptions.TreeMaxDepth -lt 0)
    $grpDepth.Controls.Add($rbDepthUnlimited)
    $d.RbDepthUnlimited = $rbDepthUnlimited

    $rbDepthLimit = New-Object System.Windows.Forms.RadioButton
    $rbDepthLimit.Text = '最大深さを制限:'
    $rbDepthLimit.Font = $d.BaseFont
    $rbDepthLimit.Location = New-Object System.Drawing.Point (162, 22)
    $rbDepthLimit.Size = New-Object System.Drawing.Size (126, 22)
    $rbDepthLimit.Checked = ([int]$InitialOptions.TreeMaxDepth -ge 0)
    $grpDepth.Controls.Add($rbDepthLimit)
    $d.RbDepthLimit = $rbDepthLimit

    $numMaxDepth = New-Object System.Windows.Forms.NumericUpDown
    $numMaxDepth.Font = $d.BaseFont
    $numMaxDepth.Minimum = 0
    $numMaxDepth.Maximum = 99
    $numMaxDepth.Value = $(if ([int]$InitialOptions.TreeMaxDepth -ge 0) { [int]$InitialOptions.TreeMaxDepth } else { 4 })
    $numMaxDepth.Enabled = $rbDepthLimit.Checked
    $numMaxDepth.Location = New-Object System.Drawing.Point (292, 21)
    $numMaxDepth.Size = New-Object System.Drawing.Size (62, 23)
    $grpDepth.Controls.Add($numMaxDepth)
    $d.NumMaxDepth = $numMaxDepth

    $lblDepthUnit = New-Object System.Windows.Forms.Label
    $lblDepthUnit.Text = '階層'
    $lblDepthUnit.Font = $d.BaseFont
    $lblDepthUnit.Location = New-Object System.Drawing.Point (358, 24)
    $lblDepthUnit.Size = New-Object System.Drawing.Size (44, 20)
    $grpDepth.Controls.Add($lblDepthUnit)

    $lblDepthHelp = New-Object System.Windows.Forms.Label
    $lblDepthHelp.Text = '目安: 0=ベース / 3=ECSサービス / 4=サービス直下（分析数値は全件から集計）'
    $lblDepthHelp.Font = $d.SmallFont
    $lblDepthHelp.ForeColor = $d.MutedText
    $lblDepthHelp.Location = New-Object System.Drawing.Point (14, 48)
    $lblDepthHelp.Size = New-Object System.Drawing.Size (398, 18)
    $grpDepth.Controls.Add($lblDepthHelp)

    $chkTreeDirsOnly = New-Object System.Windows.Forms.CheckBox
    $chkTreeDirsOnly.Text = 'ディレクトリのみ出力（ファイル行を除外して軽量化）'
    $chkTreeDirsOnly.Font = $d.BaseFont
    $chkTreeDirsOnly.Checked = [bool]$InitialOptions.TreeDirsOnly
    $chkTreeDirsOnly.Location = New-Object System.Drawing.Point (14, 70)
    $chkTreeDirsOnly.Size = New-Object System.Drawing.Size (396, 22)
    $grpDepth.Controls.Add($chkTreeDirsOnly)
    $d.ChkTreeDirsOnly = $chkTreeDirsOnly

    $lblDepthPreview = New-Object System.Windows.Forms.Label
    $lblDepthPreview.Text = 'ディレクトリ構造 出力対象: -'
    $lblDepthPreview.Font = $d.BoldFont
    $lblDepthPreview.ForeColor = $d.Navy
    $lblDepthPreview.Location = New-Object System.Drawing.Point (14, 96)
    $lblDepthPreview.Size = New-Object System.Drawing.Size (396, 20)
    $grpDepth.Controls.Add($lblDepthPreview)
    $d.LblDepthPreview = $lblDepthPreview

    # --- 2C. 特定工程のスキップ・高速化 (右下カラム) ---
    $grpSkip = New-Object System.Windows.Forms.GroupBox
    $grpSkip.Text = '4. 特定工程のスキップ・高速化'
    $grpSkip.Font = $d.BoldFont
    $grpSkip.Location = New-Object System.Drawing.Point (428, 250)
    $grpSkip.Size = New-Object System.Drawing.Size (420, 162)
    $grpSkip.BackColor = $d.CardBg
    $bodyPanel.Controls.Add($grpSkip)
    $d.GrpSkip = $grpSkip

    $chkSkipTree = New-Object System.Windows.Forms.CheckBox
    $chkSkipTree.Text = 'ディレクトリ構造の出力をスキップ'
    $chkSkipTree.Font = $d.BaseFont
    $chkSkipTree.Checked = (-not [bool]$InitialOptions.IncludeSheets['Tree'])
    $chkSkipTree.Location = New-Object System.Drawing.Point (14, 21)
    $chkSkipTree.Size = New-Object System.Drawing.Size (396, 21)
    $grpSkip.Controls.Add($chkSkipTree)
    $d.ChkSkipTree = $chkSkipTree

    $chkSkipDeleteTargets = New-Object System.Windows.Forms.CheckBox
    $chkSkipDeleteTargets.Text = '削除対象一覧の出力をスキップ（ファイル・ディレクトリ）'
    $chkSkipDeleteTargets.Font = $d.BaseFont
    $chkSkipDeleteTargets.Checked = ((-not [bool]$InitialOptions.IncludeSheets['DeleteFiles']) -and (-not [bool]$InitialOptions.IncludeSheets['DeleteDirs']))
    $chkSkipDeleteTargets.Location = New-Object System.Drawing.Point (14, 43)
    $chkSkipDeleteTargets.Size = New-Object System.Drawing.Size (396, 21)
    $grpSkip.Controls.Add($chkSkipDeleteTargets)
    $d.ChkSkipDeleteTargets = $chkSkipDeleteTargets

    $chkSkipAnalytics = New-Object System.Windows.Forms.CheckBox
    $chkSkipAnalytics.Text = '詳細分析の集計をスキップ（分析シートを除外）'
    $chkSkipAnalytics.Font = $d.BaseFont
    $chkSkipAnalytics.Checked = [bool]$InitialOptions.SkipAnalytics
    $chkSkipAnalytics.Location = New-Object System.Drawing.Point (14, 65)
    $chkSkipAnalytics.Size = New-Object System.Drawing.Size (396, 21)
    $grpSkip.Controls.Add($chkSkipAnalytics)
    $d.ChkSkipAnalytics = $chkSkipAnalytics

    $chkSkipPageSetup = New-Object System.Windows.Forms.CheckBox
    $chkSkipPageSetup.Text = '印刷設定（ページ設定）をスキップ（大幅高速化）'
    $chkSkipPageSetup.Font = $d.BaseFont
    $chkSkipPageSetup.Checked = [bool]$InitialOptions.SkipPageSetup
    $chkSkipPageSetup.Location = New-Object System.Drawing.Point (14, 87)
    $chkSkipPageSetup.Size = New-Object System.Drawing.Size (396, 21)
    $grpSkip.Controls.Add($chkSkipPageSetup)
    $d.ChkSkipPageSetup = $chkSkipPageSetup

    $chkSkipCondFmt = New-Object System.Windows.Forms.CheckBox
    $chkSkipCondFmt.Text = '条件付き書式・オートフィルタをスキップ（大量行向け）'
    $chkSkipCondFmt.Font = $d.BaseFont
    $chkSkipCondFmt.Checked = [bool]$InitialOptions.SkipConditionalFormatting
    $chkSkipCondFmt.Location = New-Object System.Drawing.Point (14, 109)
    $chkSkipCondFmt.Size = New-Object System.Drawing.Size (396, 21)
    $grpSkip.Controls.Add($chkSkipCondFmt)
    $d.ChkSkipCondFmt = $chkSkipCondFmt

    $lblPreset = New-Object System.Windows.Forms.Label
    $lblPreset.Text = 'プリセット:'
    $lblPreset.Font = $d.SmallFont
    $lblPreset.ForeColor = $d.MutedText
    $lblPreset.Location = New-Object System.Drawing.Point (14, 136)
    $lblPreset.Size = New-Object System.Drawing.Size (62, 18)
    $grpSkip.Controls.Add($lblPreset)

    $btnPresetStandard = New-Object System.Windows.Forms.Button
    $btnPresetStandard.Text = '標準 (全出力)'
    $btnPresetStandard.Font = $d.SmallFont
    $btnPresetStandard.Location = New-Object System.Drawing.Point (78, 132)
    $btnPresetStandard.Size = New-Object System.Drawing.Size (96, 24)
    $grpSkip.Controls.Add($btnPresetStandard)

    $btnPresetLight = New-Object System.Windows.Forms.Button
    $btnPresetLight.Text = '軽量 (深さ4)'
    $btnPresetLight.Font = $d.SmallFont
    $btnPresetLight.Location = New-Object System.Drawing.Point (180, 132)
    $btnPresetLight.Size = New-Object System.Drawing.Size (98, 24)
    $grpSkip.Controls.Add($btnPresetLight)

    $btnPresetFast = New-Object System.Windows.Forms.Button
    $btnPresetFast.Text = '最速 (構造スキップ)'
    $btnPresetFast.Font = $d.SmallFont
    $btnPresetFast.Location = New-Object System.Drawing.Point (284, 132)
    $btnPresetFast.Size = New-Object System.Drawing.Size (126, 24)
    $grpSkip.Controls.Add($btnPresetFast)

    # --- 5. 処理時間予定パネル ---
    $pnlEstimate = New-Object System.Windows.Forms.Panel
    $pnlEstimate.Location = New-Object System.Drawing.Point (12, 420)
    $pnlEstimate.Size = New-Object System.Drawing.Size ($contentW, 68)
    $pnlEstimate.BackColor = $d.NormalBannerBg
    $pnlEstimate.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $bodyPanel.Controls.Add($pnlEstimate)
    $d.PnlEstimate = $pnlEstimate

    $lblEstCaption = New-Object System.Windows.Forms.Label
    $lblEstCaption.Text = '処理時間予定:'
    $lblEstCaption.Font = $d.BoldFont
    $lblEstCaption.ForeColor = $d.Navy
    $lblEstCaption.Location = New-Object System.Drawing.Point (12, 10)
    $lblEstCaption.Size = New-Object System.Drawing.Size (96, 20)
    $pnlEstimate.Controls.Add($lblEstCaption)

    $lblEstDuration = New-Object System.Windows.Forms.Label
    $lblEstDuration.Text = '-'
    $lblEstDuration.Font = $d.BigEstFont
    $lblEstDuration.ForeColor = $d.Navy
    $lblEstDuration.Location = New-Object System.Drawing.Point (110, 6)
    $lblEstDuration.Size = New-Object System.Drawing.Size (180, 26)
    $pnlEstimate.Controls.Add($lblEstDuration)
    $d.LblEstDuration = $lblEstDuration

    $lblEstCounts = New-Object System.Windows.Forms.Label
    $lblEstCounts.Text = '出力シート: - / 対象行: -'
    $lblEstCounts.Font = $d.BaseFont
    $lblEstCounts.ForeColor = $d.TextColor
    $lblEstCounts.Location = New-Object System.Drawing.Point (296, 10)
    $lblEstCounts.Size = New-Object System.Drawing.Size (526, 20)
    $pnlEstimate.Controls.Add($lblEstCounts)
    $d.LblEstCounts = $lblEstCounts

    $lblEstAdvice = New-Object System.Windows.Forms.Label
    $lblEstAdvice.Text = 'レポートファイルを選択すると、階層数・行数と処理時間の目安を表示します。'
    $lblEstAdvice.Font = $d.SmallFont
    $lblEstAdvice.ForeColor = $d.TextColor
    $lblEstAdvice.Location = New-Object System.Drawing.Point (12, 36)
    $lblEstAdvice.Size = New-Object System.Drawing.Size (810, 28)
    $pnlEstimate.Controls.Add($lblEstAdvice)
    $d.LblEstAdvice = $lblEstAdvice

    # --- 6. 進捗・実行ログ ---
    $grpProgress = New-Object System.Windows.Forms.GroupBox
    $grpProgress.Text = '5. 進捗状況・実行ログ'
    $grpProgress.Font = $d.BoldFont
    $grpProgress.Location = New-Object System.Drawing.Point (12, 494)
    $grpProgress.Size = New-Object System.Drawing.Size ($contentW, 148)
    $grpProgress.BackColor = $d.CardBg
    $bodyPanel.Controls.Add($grpProgress)

    $progressBar = New-Object System.Windows.Forms.ProgressBar
    $progressBar.Minimum = 0
    $progressBar.Maximum = 100
    $progressBar.Value = 0
    $progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
    $progressBar.Location = New-Object System.Drawing.Point (12, 22)
    $progressBar.Size = New-Object System.Drawing.Size (748, 22)
    $grpProgress.Controls.Add($progressBar)
    $d.ProgressBar = $progressBar

    $lblPercent = New-Object System.Windows.Forms.Label
    $lblPercent.Text = '0%'
    $lblPercent.Font = $d.PctFont
    $lblPercent.ForeColor = $d.Navy
    $lblPercent.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $lblPercent.Location = New-Object System.Drawing.Point (764, 21)
    $lblPercent.Size = New-Object System.Drawing.Size (58, 24)
    $grpProgress.Controls.Add($lblPercent)
    $d.LblPercent = $lblPercent

    $lblStatus = New-Object System.Windows.Forms.Label
    $lblStatus.Text = '待機中'
    $lblStatus.Font = $d.BaseFont
    $lblStatus.ForeColor = $d.TextColor
    $lblStatus.Location = New-Object System.Drawing.Point (12, 48)
    $lblStatus.Size = New-Object System.Drawing.Size (810, 20)
    $grpProgress.Controls.Add($lblStatus)
    $d.LblStatus = $lblStatus

    $txtLog = New-Object System.Windows.Forms.TextBox
    $txtLog.Font = $d.SmallFont
    $txtLog.Multiline = $true
    $txtLog.ReadOnly = $true
    $txtLog.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
    $txtLog.BackColor = [System.Drawing.Color]::FromArgb(0xFB, 0xFC, 0xFD)
    $txtLog.Location = New-Object System.Drawing.Point (12, 70)
    $txtLog.Size = New-Object System.Drawing.Size (812, 68)
    $grpProgress.Controls.Add($txtLog)
    $d.TxtLog = $txtLog

    $exportTimer = New-Object System.Windows.Forms.Timer
    $exportTimer.Interval = 100
    $d.ExportTimer = $exportTimer

    $scanTimer = New-Object System.Windows.Forms.Timer
    $scanTimer.Interval = 80
    $d.ScanTimer = $scanTimer

    # --- ヘルパー (すべて $d のみを参照し GetNewClosure() で束縛) ---
    $d.AppendLog = {
        param([string]$Line)
        if ([string]::IsNullOrEmpty($Line)) { return }
        if ($d.TxtLog.TextLength -gt 0) {
            $d.TxtLog.AppendText("`r`n" + $Line)
        }
        else {
            $d.TxtLog.AppendText($Line)
        }
        $d.TxtLog.SelectionStart = $d.TxtLog.TextLength
        $d.TxtLog.ScrollToCaret()
    }.GetNewClosure()

    $d.GetCurrentOptions = {
        $inc = @{}
        foreach ($key in @($d.SheetCheckBoxes.Keys)) {
            $inc[$key] = [bool]$d.SheetCheckBoxes[$key].Checked
        }
        $maxDepth = -1
        if ($d.RbDepthLimit.Checked) {
            $maxDepth = [int]$d.NumMaxDepth.Value
        }
        return (New-ExportOptions `
                -TreeMaxDepth $maxDepth `
                -TreeDirsOnly ([bool]$d.ChkTreeDirsOnly.Checked) `
                -SkipAnalytics ([bool]$d.ChkSkipAnalytics.Checked) `
                -SkipPageSetup ([bool]$d.ChkSkipPageSetup.Checked) `
                -SkipConditionalFormatting ([bool]$d.ChkSkipCondFmt.Checked) `
                -IncludeSheets $inc)
    }.GetNewClosure()

    $d.SetEditingEnabled = {
        param([bool]$Enabled)
        $d.GrpFiles.Enabled = $Enabled
        $d.GrpSheets.Enabled = $Enabled
        $d.GrpSkip.Enabled = $Enabled
        $d.GrpDepth.Enabled = ($Enabled -and $d.SheetCheckBoxes['Tree'].Checked)
        $d.BtnCancel.Enabled = (-not $Enabled)
    }.GetNewClosure()

    $d.SyncControlsFromState = {
        $treeEnabled = [bool]$d.SheetCheckBoxes['Tree'].Checked
        $d.ChkSkipTree.Checked = (-not $treeEnabled)
        $d.GrpDepth.Enabled = ((-not $d.State.IsRunning) -and $treeEnabled)
        $d.NumMaxDepth.Enabled = $d.RbDepthLimit.Checked

        $d.ChkSkipDeleteTargets.Checked = ((-not [bool]$d.SheetCheckBoxes['DeleteFiles'].Checked) -and (-not [bool]$d.SheetCheckBoxes['DeleteDirs'].Checked))

        if ($d.ChkSkipAnalytics.Checked) {
            $d.SheetCheckBoxes['Analysis'].Checked = $false
            $d.SheetCheckBoxes['Analysis'].Enabled = $false
        }
        else {
            $d.SheetCheckBoxes['Analysis'].Enabled = $true
        }
    }.GetNewClosure()

    $d.UpdateEstimateDisplay = {
        $options = & $d.GetCurrentOptions
        $preview = $d.State.Preview
        if ($null -eq $preview) {
            foreach ($def in (Get-ExportSheetCatalog)) {
                $d.SheetCheckBoxes[$def.Key].Text = $def.Name
            }
            $d.LblDepthPreview.Text = 'ディレクトリ構造 出力対象: -'
            $d.LblEstDuration.Text = '-'
            $d.LblEstDuration.ForeColor = $d.Navy
            $d.LblEstCounts.Text = '出力シート: - / 対象行: -'
            $d.PnlEstimate.BackColor = $d.NormalBannerBg
            if ($d.State.IsScanning) {
                $d.LblEstAdvice.Text = 'レポートファイルをスキャンして行数・階層数と予定時間を計算しています...'
                $d.LblEstAdvice.ForeColor = $d.Navy
            }
            else {
                $d.LblEstAdvice.Text = 'レポートファイルを選択すると、階層数・行数と処理時間の目安を表示します。'
                $d.LblEstAdvice.ForeColor = $d.TextColor
            }
            $d.BtnStart.Enabled = $false
            $d.State.LastEstimate = $null
            return
        }

        $est = Get-EstimatedExportDuration -Preview $preview -Options $options
        $d.State.LastEstimate = $est

        foreach ($def in (Get-ExportSheetCatalog)) {
            $se = $est.SheetEstimates[$def.Key]
            $labelText = $def.Name
            switch ($def.Key) {
                'Tree' {
                    $labelText = ('{0} ({1} 行 / {2})' -f $def.Name, $se.RowCount.ToString('#,##0'), $se.FormattedSeconds)
                }
                'DeleteFiles' {
                    $labelText = ('{0} ({1} 件 / {2})' -f $def.Name, $se.RowCount.ToString('#,##0'), $se.FormattedSeconds)
                }
                'DeleteDirs' {
                    $labelText = ('{0} ({1} 件 / {2})' -f $def.Name, $se.RowCount.ToString('#,##0'), $se.FormattedSeconds)
                }
                default {
                    $labelText = ('{0} ({1})' -f $def.Name, $se.FormattedSeconds)
                }
            }
            $d.SheetCheckBoxes[$def.Key].Text = $labelText
        }

        if (-not [bool]$options.IncludeSheets['Tree']) {
            $d.LblDepthPreview.Text = 'ディレクトリ構造 出力対象: スキップ設定（出力しません）'
            $d.LblDepthPreview.ForeColor = $d.MutedText
        }
        elseif ($preview.InventoryEntryCount -eq 0) {
            $d.LblDepthPreview.Text = 'ディレクトリ構造 出力対象: 0 行（元レポートに構造データなし）'
            $d.LblDepthPreview.ForeColor = $d.MutedText
        }
        else {
            $pctTree = Format-PercentText $est.TreeRowCount $preview.InventoryEntryCount
            $depthNote = ''
            if ($null -ne $preview.ReportMaxDepth) {
                $depthNote = " / 元レポート上限: 深さ $($preview.ReportMaxDepth)"
            }
            elseif ($preview.MaxObservedDepth -ge 0) {
                $depthNote = " / 最大深さ: $($preview.MaxObservedDepth)"
            }
            $d.LblDepthPreview.Text = ('出力対象: {0} / {1} 行 ({2}){3}' -f $est.TreeRowCount.ToString('#,##0'), $preview.InventoryEntryCount.ToString('#,##0'), $pctTree, $depthNote)
            $d.LblDepthPreview.ForeColor = $(if ($est.TreeRowCount -ge 30000) { $d.WarnColor } else { $d.Navy })
        }

        $d.LblEstDuration.Text = $est.FormattedDuration
        $d.LblEstCounts.Text = ('出力シート: {0} / 9 件  |  出力予定行数: 約 {1} 行' -f $est.EnabledSheetCount, $est.TotalWrittenRows.ToString('#,##0'))
        $d.LblEstAdvice.Text = $est.Recommendation
        switch ($est.Severity) {
            'Blocked' {
                $d.PnlEstimate.BackColor = $d.HeavyBannerBg
                $d.LblEstDuration.ForeColor = $d.WarnColor
                $d.LblEstAdvice.ForeColor = $d.WarnColor
            }
            'Heavy' {
                $d.PnlEstimate.BackColor = $d.HeavyBannerBg
                $d.LblEstDuration.ForeColor = $d.WarnColor
                $d.LblEstAdvice.ForeColor = $d.WarnColor
            }
            'Warning' {
                $d.PnlEstimate.BackColor = $d.WarnBannerBg
                $d.LblEstDuration.ForeColor = $d.AmberColor
                $d.LblEstAdvice.ForeColor = $d.AmberColor
            }
            default {
                $d.PnlEstimate.BackColor = $d.NormalBannerBg
                $d.LblEstDuration.ForeColor = $d.Navy
                $d.LblEstAdvice.ForeColor = $d.TextColor
            }
        }
        $d.BtnStart.Enabled = ((-not $d.State.IsRunning) -and (-not $d.State.IsScanning) -and ($est.Severity -ne 'Blocked') -and (-not [string]::IsNullOrWhiteSpace($d.TxtInput.Text)))
    }.GetNewClosure()

    $d.ApplyLoadedPreview = {
        param($PreviewObj)
        $d.State.Preview = $PreviewObj
        $d.State.IsScanning = $false
        $sizeText = Format-ByteSize $PreviewObj.FileSizeBytes
        $depthText = $(if ($PreviewObj.MaxObservedDepth -ge 0) { [string]$PreviewObj.MaxObservedDepth } else { '-' })
        $reportLimitText = $(if ($null -ne $PreviewObj.ReportMaxDepth) { " (元制限: $($PreviewObj.ReportMaxDepth))" } else { '' })
        $d.LblFileSummary.Text = ('サイズ: {0} / 総行数: {1} 行 / 構造行: {2} 行 (最大深さ: {3}{4}) / 削除ファイル: {5} 件 / 削除ディレクトリ: {6} 件' -f `
                $sizeText, `
                $PreviewObj.TotalLines.ToString('#,##0'), `
                $PreviewObj.InventoryEntryCount.ToString('#,##0'), `
                $depthText, `
                $reportLimitText, `
                $PreviewObj.DeleteFileCount.ToString('#,##0'), `
                $PreviewObj.DeleteDirCount.ToString('#,##0'))
        $d.LblFileSummary.ForeColor = $d.TextColor

        $d.State.SuppressEvents = $true
        try {
            if ($PreviewObj.MaxObservedDepth -ge 0) {
                $d.NumMaxDepth.Maximum = [Math]::Max(99, [int]$PreviewObj.MaxObservedDepth)
            }
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
        if (-not $d.State.IsRunning) {
            $d.LblStatus.Text = '設定を確認して「Excel作成開始」を押してください。'
        }
    }.GetNewClosure()

    $d.DisposeScanWorker = {
        $d.ScanTimer.Stop()
        if ($null -ne $d.State.ScanSyncState) {
            $d.State.ScanSyncState['CancelRequested'] = $true
            $d.State.ScanSyncState = $null
        }
        if ($null -ne $d.State.ScanPowerShell) {
            try { $d.State.ScanPowerShell.Stop() } catch {}
            try { $d.State.ScanPowerShell.Dispose() } catch {}
            $d.State.ScanPowerShell = $null
        }
        if ($null -ne $d.State.ScanRunspace) {
            try { $d.State.ScanRunspace.Close() } catch {}
            try { $d.State.ScanRunspace.Dispose() } catch {}
            $d.State.ScanRunspace = $null
        }
        $d.State.ScanAsync = $null
    }.GetNewClosure()

    $d.LoadInputFile = {
        param(
            [string]$Path,
            [bool]$ForceSync = $false
        )
        & $d.DisposeScanWorker
        $d.State.ScanSeq++
        $seq = $d.State.ScanSeq
        $d.State.Preview = $null

        $cleanPath = $(if ($null -eq $Path) { '' } else { $Path.Trim().Trim('"') })
        if ([string]::IsNullOrWhiteSpace($cleanPath)) {
            $d.State.IsScanning = $false
            $d.LblFileSummary.Text = 'レポート (.txt) を「参照...」で選択するか、この画面へドラッグ＆ドロップしてください。'
            $d.LblFileSummary.ForeColor = $d.MutedText
            & $d.UpdateEstimateDisplay
            return
        }
        $fullPath = ''
        try {
            $fullPath = Resolve-ReportFilePath $cleanPath
        }
        catch {
            $d.State.IsScanning = $false
            $d.LblFileSummary.Text = '無効なファイルパスです: ' + $_.Exception.Message
            $d.LblFileSummary.ForeColor = $d.WarnColor
            & $d.UpdateEstimateDisplay
            return
        }
        if (-not (Test-Path -LiteralPath $fullPath -PathType Leaf)) {
            $d.State.IsScanning = $false
            $d.LblFileSummary.Text = "ファイルが見つかりません: $fullPath"
            $d.LblFileSummary.ForeColor = $d.WarnColor
            & $d.UpdateEstimateDisplay
            return
        }
        $d.State.SuppressEvents = $true
        try {
            $d.TxtInput.Text = $fullPath
            if (-not $d.State.OutputEditedManually -or [string]::IsNullOrWhiteSpace($d.TxtOutput.Text)) {
                $dir = [System.IO.Path]::GetDirectoryName($fullPath)
                $base = [System.IO.Path]::GetFileNameWithoutExtension($fullPath)
                $d.TxtOutput.Text = Join-Path $dir ($base + '.xlsx')
                $d.State.OutputEditedManually = $false
            }
        }
        finally {
            $d.State.SuppressEvents = $false
        }

        $fileInfo = New-Object System.IO.FileInfo $fullPath
        if ($ForceSync -or $fileInfo.Length -lt 2097152) {
            try {
                $preview = Get-CleanupReportPreview -Path $fullPath
                & $d.ApplyLoadedPreview $preview
            }
            catch {
                $d.State.IsScanning = $false
                $d.LblFileSummary.Text = 'ファイル読み込みエラー: ' + $_.Exception.Message
                $d.LblFileSummary.ForeColor = $d.WarnColor
                & $d.UpdateEstimateDisplay
            }
            return
        }

        # 大容量ファイルはバックグラウンド Runspace でスキャンし、UI を固めない
        $d.State.IsScanning = $true
        $d.State.ScanActiveSeq = $seq
        $d.State.ScanTargetPath = $fullPath
        $scanSync = [hashtable]::Synchronized(@{ CancelRequested = $false })
        $d.State.ScanSyncState = $scanSync
        $d.LblFileSummary.Text = ('大容量レポート ({0}) をスキャンしています...' -f (Format-ByteSize $fileInfo.Length))
        $d.LblFileSummary.ForeColor = $d.Navy
        & $d.UpdateEstimateDisplay

        $rs = [runspacefactory]::CreateRunspace()
        $rs.ApartmentState = [System.Threading.ApartmentState]::STA
        $rs.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
        $rs.Open()
        $ps = [powershell]::Create()
        $ps.Runspace = $rs
        [void]$ps.AddScript({
            param($ScriptPath, $TargetPath, $ScanSync)
            Set-StrictMode -Version 2.0
            $ErrorActionPreference = 'Stop'
            # Windows PowerShell 5.1 では別 Runspace から同一ファイルを直接ドットソースすると
            # PowerShell class の静的 SessionState が上書きされ、Runspace 破棄後に親側が壊れるため
            # テキストから独立した ScriptBlock として読み込む。
            $scriptCode = [System.IO.File]::ReadAllText($ScriptPath, [System.Text.Encoding]::UTF8)
            . ([scriptblock]::Create($scriptCode))
            return (Get-CleanupReportPreview -Path $TargetPath -ProgressState $ScanSync)
        }).AddArgument($d.ConverterScriptPath).AddArgument($fullPath).AddArgument($scanSync)
        $d.State.ScanRunspace = $rs
        $d.State.ScanPowerShell = $ps
        $d.State.ScanAsync = $ps.BeginInvoke()
        $d.ScanTimer.Start()
    }.GetNewClosure()

    $scanTimer.Add_Tick({
        if ($null -eq $d.State.ScanAsync -or (-not $d.State.ScanAsync.IsCompleted)) {
            return
        }
        $seq = $d.State.ScanActiveSeq
        $ps = $d.State.ScanPowerShell
        $async = $d.State.ScanAsync
        $previewObj = $null
        $scanError = ''
        try {
            $res = $ps.EndInvoke($async)
            if ($null -ne $res -and $res.Count -gt 0) {
                $previewObj = $res[$res.Count - 1]
            }
            if ($ps.HadErrors -and $ps.Streams.Error.Count -gt 0) {
                $scanError = [string]$ps.Streams.Error[0].Exception.Message
            }
        }
        catch {
            $scanError = [string]$_.Exception.Message
        }
        finally {
            & $d.DisposeScanWorker
        }
        if ($seq -ne $d.State.ScanSeq) {
            return
        }
        if (-not [string]::IsNullOrEmpty($scanError) -or $null -eq $previewObj) {
            $d.State.IsScanning = $false
            $d.LblFileSummary.Text = 'スキャン失敗: ' + $(if ($scanError) { $scanError } else { 'レポートを読み取れませんでした。' })
            $d.LblFileSummary.ForeColor = $d.WarnColor
            & $d.UpdateEstimateDisplay
            return
        }
        & $d.ApplyLoadedPreview $previewObj
    }.GetNewClosure())

    $d.DisposeExportWorker = {
        $d.ExportTimer.Stop()
        if ($null -ne $d.State.ExportPowerShell) {
            try {
                if ($null -ne $d.State.ExportAsync -and $d.State.ExportAsync.IsCompleted) {
                    [void]$d.State.ExportPowerShell.EndInvoke($d.State.ExportAsync)
                }
            }
            catch {}
            try { $d.State.ExportPowerShell.Dispose() } catch {}
            $d.State.ExportPowerShell = $null
        }
        if ($null -ne $d.State.ExportRunspace) {
            try { $d.State.ExportRunspace.Close() } catch {}
            try { $d.State.ExportRunspace.Dispose() } catch {}
            $d.State.ExportRunspace = $null
        }
        $d.State.ExportAsync = $null
    }.GetNewClosure()

    $d.StartExport = {
        if ($d.State.IsRunning -or $d.State.IsScanning) {
            return
        }
        $inputPath = $d.TxtInput.Text.Trim().Trim('"')
        $outputPath = $d.TxtOutput.Text.Trim().Trim('"')
        try {
            if ([string]::IsNullOrWhiteSpace($inputPath) -or -not (Test-Path -LiteralPath $inputPath -PathType Leaf)) {
                if (-not $d.State.SuppressMessageBoxes) {
                    [System.Windows.Forms.MessageBox]::Show($d.Form, '有効な入力レポートファイル (.txt) を指定してください。', '入力エラー', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                }
                return
            }
            $inputPath = Resolve-ReportFilePath $inputPath
            if ([string]::IsNullOrWhiteSpace($outputPath)) {
                $dir = [System.IO.Path]::GetDirectoryName($inputPath)
                $base = [System.IO.Path]::GetFileNameWithoutExtension($inputPath)
                $outputPath = Join-Path $dir ($base + '.xlsx')
                $d.TxtOutput.Text = $outputPath
            }
            else {
                $outputPath = Resolve-ReportFilePath $outputPath
            }
        }
        catch {
            if (-not $d.State.SuppressMessageBoxes) {
                [System.Windows.Forms.MessageBox]::Show($d.Form, ('ファイルパスが無効です: ' + $_.Exception.Message), '入力エラー', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
            }
            return
        }
        $options = & $d.GetCurrentOptions
        if ($null -ne $d.State.LastEstimate -and $d.State.LastEstimate.Severity -eq 'Blocked') {
            if (-not $d.State.SuppressMessageBoxes) {
                [System.Windows.Forms.MessageBox]::Show($d.Form, $d.State.LastEstimate.Recommendation, '出力設定の確認', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
            }
            return
        }

        $d.State.IsRunning = $true
        $d.BtnStart.Enabled = $false
        $d.BtnOpenExcel.Enabled = $false
        $d.BtnOpenFolder.Enabled = $false
        & $d.SetEditingEnabled $false
        $d.ProgressBar.Value = 0
        $d.LblPercent.Text = '0%'
        $d.LblStatus.ForeColor = $d.Navy
        $d.LblStatus.Text = '処理を開始しています...'
        $d.TxtLog.Clear()
        & $d.AppendLog ('[{0}] Excel変換を開始します。予定時間: {1}' -f (Get-Date -Format 'HH:mm:ss'), $(if ($null -ne $d.State.LastEstimate) { $d.State.LastEstimate.FormattedDuration } else { '-' }))

        $syncState = [hashtable]::Synchronized(@{
                Percent         = 0
                Status          = '処理を開始しています...'
                CancelRequested = $false
                Completed       = $false
                Cancelled       = $false
                Succeeded       = $false
                OutputFile      = ''
                ErrorMessage    = ''
                Logs            = [System.Collections.Queue]::Synchronized((New-Object System.Collections.Queue))
            })
        $d.State.ExportSyncState = $syncState
        $d.State.ExportEstSeconds = $(if ($null -ne $d.State.LastEstimate) { [double]$d.State.LastEstimate.TotalSeconds } else { 15.0 })
        $d.State.ExportStopwatch = [System.Diagnostics.Stopwatch]::StartNew()

        $rs = [runspacefactory]::CreateRunspace()
        $rs.ApartmentState = [System.Threading.ApartmentState]::STA
        $rs.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
        $rs.Open()
        $ps = [powershell]::Create()
        $ps.Runspace = $rs
        [void]$ps.AddScript({
            param($ScriptPath, $InFile, $OutFile, $ExportOpts, $Sync)
            Set-StrictMode -Version 2.0
            $ErrorActionPreference = 'Stop'
            try {
                # 別 Runspace 破棄時に親側の PowerShell class SessionState を壊さないよう独立 ScriptBlock で読み込む
                $scriptCode = [System.IO.File]::ReadAllText($ScriptPath, [System.Text.Encoding]::UTF8)
                . ([scriptblock]::Create($scriptCode))
                $written = Export-CleanupReportToExcel -InputFile $InFile -OutputFile $OutFile -Options $ExportOpts -ProgressState $Sync
                $Sync['OutputFile'] = [string]$written
                $Sync['Percent'] = 100
                $Sync['Succeeded'] = $true
            }
            catch [System.OperationCanceledException] {
                $Sync['Cancelled'] = $true
                $Sync['Status'] = '処理を中止しました。'
                $Sync['Logs'].Enqueue(('[{0}] ユーザーにより処理が中止されました。' -f (Get-Date -Format 'HH:mm:ss')))
            }
            catch {
                $Sync['ErrorMessage'] = [string]$_.Exception.Message
                $Sync['Status'] = 'エラーが発生しました。'
                $Sync['Logs'].Enqueue(('[{0}] [ERROR] {1}' -f (Get-Date -Format 'HH:mm:ss'), $_.Exception.Message))
            }
            finally {
                $Sync['Completed'] = $true
            }
        }).AddArgument($d.ConverterScriptPath).AddArgument($inputPath).AddArgument($outputPath).AddArgument($options).AddArgument($syncState)

        $d.State.ExportRunspace = $rs
        $d.State.ExportPowerShell = $ps
        $d.State.ExportAsync = $ps.BeginInvoke()
        $d.ExportTimer.Start()
    }.GetNewClosure()

    $exportTimer.Add_Tick({
        $sync = $d.State.ExportSyncState
        if ($null -eq $sync) { return }
        $logs = $sync['Logs']
        while ($logs.Count -gt 0) {
            try {
                $line = [string]$logs.Dequeue()
                & $d.AppendLog $line
            }
            catch {
                break
            }
        }
        $pct = [Math]::Min(100, [Math]::Max(0, [int]$sync['Percent']))
        $d.ProgressBar.Value = $pct
        $d.LblPercent.Text = ('{0}%' -f $pct)

        $elapsed = $d.State.ExportStopwatch.Elapsed
        $elapsedText = Format-ElapsedClock -Elapsed $elapsed
        if (-not [bool]$sync['Completed']) {
            $etaText = ''
            if ($pct -ge 5 -and $pct -lt 100 -and $elapsed.TotalSeconds -ge 1.0) {
                $rateRem = ($elapsed.TotalSeconds * (100 - $pct)) / [double]$pct
                $estRem = [Math]::Max(0.0, $d.State.ExportEstSeconds - $elapsed.TotalSeconds)
                $weight = [Math]::Min(1.0, [double]$pct / 40.0)
                $blended = ($rateRem * $weight) + ($estRem * (1.0 - $weight))
                $etaText = ' / 残り目安 ' + (Format-DurationJa -Seconds $blended)
            }
            $d.LblStatus.Text = ('{0}  （経過 {1}{2}）' -f [string]$sync['Status'], $elapsedText, $etaText)
            return
        }

        $d.State.ExportStopwatch.Stop()
        & $d.DisposeExportWorker
        $d.State.IsRunning = $false
        & $d.SetEditingEnabled $true

        if ([bool]$sync['Succeeded']) {
            $d.ProgressBar.Value = 100
            $d.LblPercent.Text = '100%'
            $d.State.LastWrittenFile = [string]$sync['OutputFile']
            $d.State.AnySucceeded = $true
            $d.LblStatus.ForeColor = $d.Navy
            $d.LblStatus.Text = ('完了しました（所要 {0}）: {1}' -f $elapsedText, $d.State.LastWrittenFile)
            $d.BtnOpenExcel.Enabled = (Test-Path -LiteralPath $d.State.LastWrittenFile -PathType Leaf)
            $d.BtnOpenFolder.Enabled = $d.BtnOpenExcel.Enabled
        }
        elseif ([bool]$sync['Cancelled']) {
            $d.LblStatus.ForeColor = $d.AmberColor
            $d.LblStatus.Text = ('処理を中止しました（経過 {0}）。設定を変更して再実行できます。' -f $elapsedText)
        }
        else {
            $errMsg = [string]$sync['ErrorMessage']
            $d.LblStatus.ForeColor = $d.WarnColor
            $d.LblStatus.Text = 'エラー: ' + $errMsg
            if (-not $d.State.SuppressMessageBoxes) {
                [System.Windows.Forms.MessageBox]::Show($d.Form, $errMsg, '変換エラー', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
            }
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    # --- イベントハンドラ ---
    $btnBrowseInput.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = 'ログクリーンアップのレポートを選択'
        $dlg.Filter = 'テキスト (*.txt)|*.txt|すべてのファイル (*.*)|*.*'
        $dlg.CheckFileExists = $true
        $dlg.Multiselect = $false
        $rawIn = $d.TxtInput.Text.Trim().Trim('"')
        if (-not [string]::IsNullOrWhiteSpace($rawIn)) {
            try {
                $existingDir = [System.IO.Path]::GetDirectoryName($rawIn)
                if (-not [string]::IsNullOrWhiteSpace($existingDir) -and (Test-Path -LiteralPath $existingDir)) {
                    $dlg.InitialDirectory = $existingDir
                }
            }
            catch {}
        }
        elseif (-not [string]::IsNullOrWhiteSpace($d.ConverterRoot) -and (Test-Path -LiteralPath $d.ConverterRoot)) {
            $dlg.InitialDirectory = $d.ConverterRoot
        }
        try {
            if ($dlg.ShowDialog($d.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $d.State.OutputEditedManually = $false
                & $d.LoadInputFile $dlg.FileName $false
            }
        }
        finally {
            $dlg.Dispose()
        }
    }.GetNewClosure())

    $btnReload.Add_Click({
        $rawIn = $d.TxtInput.Text.Trim().Trim('"')
        if (-not [string]::IsNullOrWhiteSpace($rawIn)) {
            & $d.LoadInputFile $rawIn $false
        }
    }.GetNewClosure())

    $btnBrowseOutput.Add_Click({
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Title = 'Excel ファイルの保存先を指定'
        $dlg.Filter = 'Excel ブック (*.xlsx)|*.xlsx'
        $dlg.DefaultExt = 'xlsx'
        $dlg.OverwritePrompt = $true
        $rawOut = $d.TxtOutput.Text.Trim().Trim('"')
        if (-not [string]::IsNullOrWhiteSpace($rawOut)) {
            try {
                $outDir = [System.IO.Path]::GetDirectoryName($rawOut)
                if (-not [string]::IsNullOrWhiteSpace($outDir) -and (Test-Path -LiteralPath $outDir)) {
                    $dlg.InitialDirectory = $outDir
                }
                $dlg.FileName = [System.IO.Path]::GetFileName($rawOut)
            }
            catch {}
        }
        try {
            if ($dlg.ShowDialog($d.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $d.State.SuppressEvents = $true
                try {
                    $d.TxtOutput.Text = $dlg.FileName
                    $d.State.OutputEditedManually = $true
                }
                finally {
                    $d.State.SuppressEvents = $false
                }
            }
        }
        finally {
            $dlg.Dispose()
        }
    }.GetNewClosure())

    $txtInput.Add_TextChanged({
        if ($d.State.SuppressEvents) { return }
        $d.State.Preview = $null
        $d.State.LastEstimate = $null
        $d.LblFileSummary.Text = '入力パスが変更されました。「再読込」を押してレポートを読み込んでください。'
        $d.LblFileSummary.ForeColor = $d.MutedText
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $txtOutput.Add_TextChanged({
        if ($d.State.SuppressEvents) { return }
        $d.State.OutputEditedManually = $true
    }.GetNewClosure())

    $form.Add_DragEnter({
        param($sender, $e)
        if (-not $d.State.IsRunning -and $e.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
            $e.Effect = [System.Windows.Forms.DragDropEffects]::Copy
        }
        else {
            $e.Effect = [System.Windows.Forms.DragDropEffects]::None
        }
    }.GetNewClosure())

    $form.Add_DragDrop({
        param($sender, $e)
        if ($d.State.IsRunning) { return }
        $files = $e.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
        if ($null -ne $files -and $files.Length -gt 0) {
            $d.State.OutputEditedManually = $false
            & $d.LoadInputFile ([string]$files[0]) $false
        }
    }.GetNewClosure())

    foreach ($key in @($sheetCheckBoxes.Keys)) {
        $sheetCheckBoxes[$key].Add_CheckedChanged({
            if ($d.State.SuppressEvents) { return }
            $d.State.SuppressEvents = $true
            try {
                & $d.SyncControlsFromState
            }
            finally {
                $d.State.SuppressEvents = $false
            }
            & $d.UpdateEstimateDisplay
        }.GetNewClosure())
    }

    $btnSelectAllSheets.Add_Click({
        $d.State.SuppressEvents = $true
        try {
            $d.ChkSkipAnalytics.Checked = $false
            foreach ($key in @($d.SheetCheckBoxes.Keys)) {
                $d.SheetCheckBoxes[$key].Checked = $true
            }
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $btnSelectMinimalSheets.Add_Click({
        $d.State.SuppressEvents = $true
        try {
            foreach ($key in @($d.SheetCheckBoxes.Keys)) {
                $d.SheetCheckBoxes[$key].Checked = ($key -eq 'Overview' -or $key -eq 'Services' -or $key -eq 'Disk' -or $key -eq 'Result')
            }
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $btnClearAllSheets.Add_Click({
        $d.State.SuppressEvents = $true
        try {
            foreach ($key in @($d.SheetCheckBoxes.Keys)) {
                $d.SheetCheckBoxes[$key].Checked = $false
            }
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $rbDepthUnlimited.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        $d.State.SuppressEvents = $true
        try {
            $d.NumMaxDepth.Enabled = $d.RbDepthLimit.Checked
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $rbDepthLimit.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        $d.State.SuppressEvents = $true
        try {
            $d.NumMaxDepth.Enabled = $d.RbDepthLimit.Checked
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $numMaxDepth.Add_ValueChanged({
        if ($d.State.SuppressEvents) { return }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $chkTreeDirsOnly.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $chkSkipTree.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        $d.State.SuppressEvents = $true
        try {
            $d.SheetCheckBoxes['Tree'].Checked = (-not $d.ChkSkipTree.Checked)
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $chkSkipDeleteTargets.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        $d.State.SuppressEvents = $true
        try {
            $includeTargets = (-not $d.ChkSkipDeleteTargets.Checked)
            $d.SheetCheckBoxes['DeleteFiles'].Checked = $includeTargets
            $d.SheetCheckBoxes['DeleteDirs'].Checked = $includeTargets
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $chkSkipAnalytics.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        $d.State.SuppressEvents = $true
        try {
            if (-not $d.ChkSkipAnalytics.Checked) {
                $d.SheetCheckBoxes['Analysis'].Enabled = $true
                $d.SheetCheckBoxes['Analysis'].Checked = $true
            }
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $chkSkipPageSetup.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $chkSkipCondFmt.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $btnPresetStandard.Add_Click({
        $d.State.SuppressEvents = $true
        try {
            foreach ($key in @($d.SheetCheckBoxes.Keys)) {
                $d.SheetCheckBoxes[$key].Checked = $true
            }
            $d.RbDepthUnlimited.Checked = $true
            $d.ChkTreeDirsOnly.Checked = $false
            $d.ChkSkipAnalytics.Checked = $false
            $d.ChkSkipPageSetup.Checked = $false
            $d.ChkSkipCondFmt.Checked = $false
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $btnPresetLight.Add_Click({
        $d.State.SuppressEvents = $true
        try {
            foreach ($key in @($d.SheetCheckBoxes.Keys)) {
                $d.SheetCheckBoxes[$key].Checked = $true
            }
            $d.RbDepthLimit.Checked = $true
            $d.NumMaxDepth.Value = [Math]::Min([int]$d.NumMaxDepth.Maximum, 4)
            $d.ChkTreeDirsOnly.Checked = $false
            $d.ChkSkipAnalytics.Checked = $false
            $d.ChkSkipPageSetup.Checked = $true
            $d.ChkSkipCondFmt.Checked = $false
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $btnPresetFast.Add_Click({
        $d.State.SuppressEvents = $true
        try {
            foreach ($key in @($d.SheetCheckBoxes.Keys)) {
                $d.SheetCheckBoxes[$key].Checked = ($key -ne 'Tree' -and $key -ne 'Analysis')
            }
            $d.ChkSkipAnalytics.Checked = $true
            $d.ChkSkipPageSetup.Checked = $true
            $d.ChkSkipCondFmt.Checked = $true
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $btnStart.Add_Click({
        & $d.StartExport
    }.GetNewClosure())

    $btnCancel.Add_Click({
        if ($d.State.IsRunning -and $null -ne $d.State.ExportSyncState) {
            $d.State.ExportSyncState['CancelRequested'] = $true
            $d.BtnCancel.Enabled = $false
            $d.LblStatus.ForeColor = $d.AmberColor
            $d.LblStatus.Text = '中止を要求しています... (Excel を安全に終了中)'
            & $d.AppendLog ('[{0}] 中止要求を受け付けました。安全に終了しています...' -f (Get-Date -Format 'HH:mm:ss'))
        }
    }.GetNewClosure())

    $btnOpenExcel.Add_Click({
        if (-not [string]::IsNullOrWhiteSpace($d.State.LastWrittenFile) -and (Test-Path -LiteralPath $d.State.LastWrittenFile -PathType Leaf)) {
            try {
                Start-Process -FilePath $d.State.LastWrittenFile
            }
            catch {
                if (-not $d.State.SuppressMessageBoxes) {
                    [System.Windows.Forms.MessageBox]::Show($d.Form, ('ファイルを開けませんでした: ' + $_.Exception.Message), 'エラー', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
                }
            }
        }
    }.GetNewClosure())

    $btnOpenFolder.Add_Click({
        if (-not [string]::IsNullOrWhiteSpace($d.State.LastWrittenFile) -and (Test-Path -LiteralPath $d.State.LastWrittenFile -PathType Leaf)) {
            try {
                Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"{0}"' -f $d.State.LastWrittenFile)
            }
            catch {
            }
        }
    }.GetNewClosure())

    $btnClose.Add_Click({
        $d.Form.Close()
    }.GetNewClosure())

    $form.Add_FormClosing({
        param($sender, $e)
        if ($d.State.IsClosing) {
            return
        }
        if ($d.State.IsRunning -and $null -ne $d.State.ExportSyncState) {
            if (-not $d.State.SuppressMessageBoxes) {
                $ans = [System.Windows.Forms.MessageBox]::Show(
                    $d.Form,
                    '現在 Excel ファイルを作成中です。処理を中止して閉じますか？',
                    '確認',
                    [System.Windows.Forms.MessageBoxButtons]::YesNo,
                    [System.Windows.Forms.MessageBoxIcon]::Question
                )
                if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) {
                    $e.Cancel = $true
                    return
                }
            }
            $d.State.IsClosing = $true
            $d.ExportTimer.Stop()
            $d.State.ExportSyncState['CancelRequested'] = $true
            $waitSw = [System.Diagnostics.Stopwatch]::StartNew()
            while (-not [bool]$d.State.ExportSyncState['Completed'] -and $waitSw.ElapsedMilliseconds -lt 10000) {
                [System.Windows.Forms.Application]::DoEvents()
                Start-Sleep -Milliseconds 50
            }
            & $d.DisposeExportWorker
            $d.State.IsRunning = $false
        }
        else {
            $d.State.IsClosing = $true
        }
        & $d.DisposeScanWorker
    }.GetNewClosure())

    # --- 初期値の反映 ---
    $d.State.SuppressEvents = $true
    try {
        if (-not [string]::IsNullOrWhiteSpace($InitialOutputFile)) {
            $d.TxtOutput.Text = $InitialOutputFile
        }
        & $d.SyncControlsFromState
    }
    finally {
        $d.State.SuppressEvents = $false
    }
    if (-not [string]::IsNullOrWhiteSpace($InitialInputFile)) {
        & $d.LoadInputFile $InitialInputFile $true
    }
    else {
        & $d.UpdateEstimateDisplay
    }

    $disposeAll = {
        & $d.DisposeExportWorker
        & $d.DisposeScanWorker
        $d.ExportTimer.Dispose()
        $d.ScanTimer.Dispose()
        $d.Form.Dispose()
        $d.BaseFont.Dispose()
        $d.BoldFont.Dispose()
        $d.SmallFont.Dispose()
        $d.TitleFont.Dispose()
        $d.BigEstFont.Dispose()
        $d.PctFont.Dispose()
    }.GetNewClosure()

    return [pscustomobject]@{
        Form        = $form
        State       = $d.State
        Controls    = [pscustomobject]@{
            InputBox              = $txtInput
            OutputBox             = $txtOutput
            FileSummaryLabel      = $lblFileSummary
            SheetCheckBoxes       = $sheetCheckBoxes
            DepthUnlimitedRadio   = $rbDepthUnlimited
            DepthLimitRadio       = $rbDepthLimit
            MaxDepthNumeric       = $numMaxDepth
            TreeDirsOnlyCheckBox  = $chkTreeDirsOnly
            DepthPreviewLabel     = $lblDepthPreview
            SkipTreeCheckBox      = $chkSkipTree
            SkipDeleteTargetsBox  = $chkSkipDeleteTargets
            SkipAnalyticsCheckBox = $chkSkipAnalytics
            SkipPageSetupCheckBox = $chkSkipPageSetup
            SkipCondFmtCheckBox   = $chkSkipCondFmt
            PresetStandardButton  = $btnPresetStandard
            PresetLightButton     = $btnPresetLight
            PresetFastButton      = $btnPresetFast
            SelectAllButton       = $btnSelectAllSheets
            SelectMinimalButton   = $btnSelectMinimalSheets
            ClearAllButton        = $btnClearAllSheets
            EstDurationLabel      = $lblEstDuration
            EstCountsLabel        = $lblEstCounts
            EstAdviceLabel        = $lblEstAdvice
            ProgressBar           = $progressBar
            PercentLabel          = $lblPercent
            StatusLabel           = $lblStatus
            LogTextBox            = $txtLog
            StartButton           = $btnStart
            CancelButton          = $btnCancel
            OpenExcelButton       = $btnOpenExcel
            OpenFolderButton      = $btnOpenFolder
            CloseButton           = $btnClose
        }
        GetOptions  = $d.GetCurrentOptions
        LoadFile    = $d.LoadInputFile
        StartExport = $d.StartExport
        Dispose     = $disposeAll
    }
}

function Show-CleanupReportDialog {
    param(
        [string]$InitialInputFile = '',
        [string]$InitialOutputFile = '',
        $InitialOptions = $null
    )
    Add-Type -AssemblyName System.Windows.Forms
    $apartment = [System.Threading.Thread]::CurrentThread.GetApartmentState()
    if ($apartment -ne [System.Threading.ApartmentState]::STA) {
        throw '設定ダイアログを開けません。PowerShell を -Sta 付きで起動するか、Convert-CleanupReportToExcel.bat を使用してください。'
    }
    $ctx = New-CleanupReportDialog -InitialInputFile $InitialInputFile -InitialOutputFile $InitialOutputFile -InitialOptions $InitialOptions
    try {
        [void]$ctx.Form.ShowDialog()
        return [pscustomobject]@{
            Succeeded  = [bool]$ctx.State.AnySucceeded
            OutputFile = [string]$ctx.State.LastWrittenFile
        }
    }
    finally {
        & $ctx.Dispose
    }
}

function Show-CleanupExcelUsage {
    Write-Host @'
使用方法:
  Convert-CleanupReportToExcel.bat
  Convert-CleanupReportToExcel.bat <レポート.txt>
  Convert-CleanupReportToExcel.bat -NoDialog <レポート.txt>
  powershell.exe -NoProfile -Sta -ExecutionPolicy Bypass -File .\Convert-CleanupReportToExcel.ps1 -ShowDialog [-InputFile <レポート.txt>]
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Convert-CleanupReportToExcel.ps1 -InputFile <レポート.txt> [-OutputFile <出力.xlsx>] [-TreeMaxDepth <N>] [-TreeDirsOnly] [-SkipTreeSheet] [-SkipDeleteTargetSheets] [-SkipAnalytics] [-SkipPageSetup] [-SkipConditionalFormatting] [-SkipSheets <シート名,...>]

bat をダブルクリック（またはテキストファイルを bat にドロップ）すると設定・進捗ダイアログが開き、
階層の深さ、処理時間予定、出力シート、スキップ工程を設定してから Excel ブックを作成できます。
ダイアログを使わずバッチ変換する場合は -NoDialog（または NO_DIALOG=1）を指定してください。
Tera Term からの受信は、同じフォルダの Fetch-CleanupReport.ttl を使います。
'@
}

if ($MyInvocation.InvocationName -ne '.') {
    Set-StrictMode -Version 2.0
    $ErrorActionPreference = 'Stop'
    try {
        $exportOptions = New-ExportOptions `
            -TreeMaxDepth $TreeMaxDepth `
            -TreeDirsOnly ([bool]$TreeDirsOnly) `
            -SkipTreeSheet ([bool]$SkipTreeSheet) `
            -SkipDeleteTargetSheets ([bool]$SkipDeleteTargetSheets) `
            -SkipAnalytics ([bool]$SkipAnalytics) `
            -SkipPageSetup ([bool]$SkipPageSetup) `
            -SkipConditionalFormatting ([bool]$SkipConditionalFormatting) `
            -SkipSheets $SkipSheets

        if ($ShowDialog -or $PickFile) {
            $dialogResult = Show-CleanupReportDialog -InitialInputFile $InputFile -InitialOutputFile $OutputFile -InitialOptions $exportOptions
            if ($dialogResult.Succeeded) {
                if (-not [string]::IsNullOrWhiteSpace($dialogResult.OutputFile)) {
                    Write-Output $dialogResult.OutputFile
                }
                exit 0
            }
            exit 2
        }
        if ([string]::IsNullOrWhiteSpace($InputFile)) {
            Show-CleanupExcelUsage
            exit 2
        }
        if ($ParseOnly) {
            if (-not (Test-Path -LiteralPath $InputFile -PathType Leaf)) {
                throw "入力ファイルが見つかりません: $InputFile"
            }
            $parsed = ConvertFrom-CleanupReportText -Path $InputFile -SkipAnalytics:([bool]$SkipAnalytics)
            Write-Output ('サービス行: {0}' -f $parsed.InventoryServices.Count)
            Write-Output ('構造行: {0}' -f $parsed.InventoryEntries.Count)
            Write-Output ('削除対象ファイル: {0}' -f $parsed.DeleteFiles.Count)
            Write-Output ('削除対象ディレクトリ: {0}' -f $parsed.DeleteDirs.Count)
            Write-Output ('警告: {0}' -f @($parsed.Warnings).Count)
            exit 0
        }
        $written = Export-CleanupReportToExcel -InputFile $InputFile -OutputFile $OutputFile -Options $exportOptions
        Write-ConvertProgress -Message '完了しました。' -Percent 100
        Write-Output $written
        exit 0
    }
    catch [System.OperationCanceledException] {
        Write-Host '処理を中止しました。'
        exit 2
    }
    catch {
        [Console]::Error.WriteLine('[ERROR] ' + $_.Exception.Message)
        exit 1
    }
}
