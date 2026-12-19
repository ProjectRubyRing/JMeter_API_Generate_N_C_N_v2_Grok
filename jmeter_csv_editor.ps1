<#
.SYNOPSIS
    JMeter CSV エディタ（jmeter_csv_editor.ps1）: JMeter の CSV Data Set Config が読み込む CSV / TSV のテストデータを、
    安全に編集する Windows 11 用の画面アプリ（Windows PowerShell 5.1。追加モジュール・Excel 不要）

.DESCRIPTION
    - 大量の行・列でも滑らかに表示します（仮想モードの表。見えている部分だけを描画）。
    - 行を選ぶと、右側の「行の詳細」に列ごとの 変数名・値・状態 を表示し、そこから値を確認・編集できます
      （改行・タブを含む値や長い値は、下の編集欄で編集）。
    - 行の自動追加（指定列以外は空白）および既存行の指定列への一括更新に対応します
      （連番 / 固定文字列+連番 / ランダム文字列 / 複数文字列の繰り返し / 範囲数値の繰り返し / 固定文字列）。
    - 指定フォルダ配下の CSV ファイルごとのデータ分布（欠損・一意性・最頻値・均等度・文字長・数値統計・
      ヒストグラム・JMeter 整合性）を一括分析し、モノトーン基調（Meiryo UI・#333333・#1A2B4C・#800020）の
      Excel ブック（.xlsx）に出力します。
    - 保存の前に、JMeter 5.6.3 の CSV Data Set と同じ規則で読み直し、指定した変数に意図どおり値が設定されるかを
      確認します。問題がある場合は、ダイアログで修正案を提示します。
    - 変更していない行は 1 文字も変えずに書き出し、保存のたびにバックアップを作り、一時ファイル経由で置き換えます。
      元に戻す / やり直し、変更箇所の色分け、読み取り専用、ほかのアプリでの変更の検知にも対応します。
    - 開いたファイルを読み込む CSV Data Set を、近くのフォルダの JMX から自動で探し、その設定
      （区切り文字・引用符・変数名・1 行目を読み飛ばすか・文字コード）を使います。

.EXAMPLE
    jmeter_csv_editor.bat
    jmeter_csv_editor.bat output\data\testdata.csv
    jmeter_csv_editor.bat -Check output\stb4\data\B01_hanbai_joken_check.csv
    jmeter_csv_editor.bat -Check data\testdata.csv -Jmx api_test.jmx -ReportJson result.json
    jmeter_csv_editor.bat -Analyze output\stb4\data -OutPath output\csv_distribution.xlsx
    jmeter_csv_editor.bat -AutoAdd data\testdata.csv -Column USER_ID -Pattern prefix-seq -Prefix USER_ -Start 1 -Pad 4 -Count 100
    jmeter_csv_editor.bat -UpdateColumn data\testdata.csv -Column PASSWORD -Pattern random -Length 12 -Charset alnum
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0)][string]$Path,
    [string]$Jmx,
    [string]$DataSet,
    [switch]$Check,
    [switch]$Analyze,
    [switch]$NoRecurse,
    [switch]$IncludeTsv,
    [int]$TopN = 10,
    [int]$MaxSheets = 30,
    [switch]$AutoAdd,
    [switch]$UpdateColumn,
    [AllowEmptyString()][string]$Column,
    [string]$Pattern = 'seq',
    [int]$Count = 10,
    [string]$Position = 'end',
    [long]$Start = 1,
    [long]$End = 10,
    [long]$Step = 1,
    [int]$Pad = 0,
    [AllowEmptyString()][string]$Prefix = '',
    [AllowEmptyString()][string]$Suffix = '',
    [int]$Length = 8,
    [int]$MaxLength = 0,
    [string]$Charset = 'alnum',
    [AllowEmptyString()][string]$CustomChars = '',
    [switch]$Unique,
    [AllowEmptyString()][string]$Seed = '',
    [AllowEmptyString()][string]$Values = '',
    [string]$ValuesSep = ',',
    [string]$ValuesFile = '',
    [switch]$KeepEmpty,
    [int]$RepeatEach = 1,
    [string]$Order = 'cycle',
    [int]$RowStart = 0,
    [int]$RowEnd = 0,
    [string]$UpdateMode = 'all',
    [string]$OutPath = '',
    [switch]$NoBackup,
    [AllowEmptyString()][string]$Delimiter,
    [AllowEmptyString()][string]$Quoted,
    [AllowEmptyString()][string]$VariableNames,
    [AllowEmptyString()][string]$IgnoreFirstLine,
    [AllowEmptyString()][string]$FileEncoding,
    [string]$ReportJson,
    [switch]$ReadOnly,
    [switch]$Help,
    [Parameter(ValueFromRemainingArguments = $true)][string[]]$Rest
)

$ErrorActionPreference = 'Stop'
$script:ToolVersion = '1.2.0'
$script:ToolName = 'JMeter CSV エディタ'
$script:BoundParams = $PSBoundParameters
$script:App = $null

# ----------------------------------------------------------------------------- 中核（C#。初回の起動時にコンパイル）
$script:CoreSource = @'
// ============================================================================
//  JMeter CSV エディタの中核（C#。Windows PowerShell 5.1 の Add-Type でコンパイル。C# 5 の文法）
//  - CSV / TSV の読み込み（JMeter 5.6.3 の CSV Data Set と同じ規則）と書き出し
//  - 編集（元に戻す / やり直し）、絞り込み、データの自動追加・列の一括更新
//  - JMeter の読み方の再現（CSVSaveService.csvReadFile / JOrphanUtils.split / FileServer）と保存前の確認
//  - 大量の行・列でも滑らかに表示する仮想モードの表（CsvGrid）と、行の詳細の表（FieldGrid）
// ============================================================================
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;

namespace JmCsvEditor
{
    // ------------------------------------------------------------------ 色（モノトーン + ミッドナイトネイビー + バーガンディ）
    public static class Theme
    {
        public static Color Text = Color.FromArgb(0x33, 0x33, 0x33);
        public static Color Accent = Color.FromArgb(0x1A, 0x2B, 0x4C);
        public static Color Warn = Color.FromArgb(0x80, 0x00, 0x20);
        public static Color Back = Color.White;
        public static Color Panel = Color.FromArgb(0xF4, 0xF4, 0xF4);
        public static Color Panel2 = Color.FromArgb(0xE9, 0xE9, 0xE9);
        public static Color Border = Color.FromArgb(0xD2, 0xD2, 0xD2);
        public static Color GridLine = Color.FromArgb(0xE2, 0xE2, 0xE2);
        public static Color Muted = Color.FromArgb(0x7A, 0x7A, 0x7A);
        public static Color AltRow = Color.FromArgb(0xFA, 0xFA, 0xFA);
        public static Color Changed = Color.FromArgb(0xE2, 0xE7, 0xF0);
        public static Color AccentSoft = Color.FromArgb(0xD5, 0xDB, 0xE6);
        public static Color Missing = Color.FromArgb(0xF3, 0xF3, 0xF3);
        public static Color MissingLine = Color.FromArgb(0xD9, 0xD9, 0xD9);
        public static Color WarnSoft = Color.FromArgb(0xF6, 0xE8, 0xEB);
    }

    // ------------------------------------------------------------------ JMeter の CSV Data Set の設定
    public sealed class ReadSettings
    {
        public string Delimiter = ",";       // JMeter の表記（\t = タブ。空欄 = カンマ）
        public bool Quoted = true;           // quotedData（引用符を解釈する）
        public string VariableNames = "";    // 空欄 = 1 行目を変数名として読む
        public bool IgnoreFirstLine = false; // 1 行目を読み飛ばす
        public string FileEncoding = "UTF-8";
        public bool Recycle = true;
        public bool StopThread = false;
        public string ShareMode = "";

        public string DelimText
        {
            get
            {
                if (Delimiter == "\\t") return "\t";
                if (string.IsNullOrEmpty(Delimiter)) return ",";
                return Delimiter;
            }
        }
        public char DelimChar { get { return DelimText[0]; } }
        public bool NamesFromHeader { get { return string.IsNullOrEmpty(VariableNames); } }
        public bool HasHeader { get { return NamesFromHeader || IgnoreFirstLine; } }
        public ReadSettings Clone() { return (ReadSettings)MemberwiseClone(); }

        public static string DelimName(string jmeterDelim)
        {
            string d = jmeterDelim ?? "";
            if (d == "\\t" || d == "\t") return "タブ";
            if (d == "" || d == ",") return "カンマ";
            if (d == ";") return "セミコロン";
            if (d == "|") return "縦線";
            if (d == " ") return "空白";
            return "「" + d + "」";
        }
        public string Describe()
        {
            string names = NamesFromHeader ? "1 行目" : ("「" + VariableNames + "」" + (IgnoreFirstLine ? "（1 行目は読み飛ばす）" : ""));
            string enc = string.IsNullOrWhiteSpace(FileEncoding) ? "（空欄）" : FileEncoding;
            return DelimName(Delimiter) + "区切り・引用符を" + (Quoted ? "解釈する" : "解釈しない") + "・文字コード " + enc + "・変数名 " + names;
        }
    }

    // ------------------------------------------------------------------ 1 件分（1 行。引用符の中の改行を含む場合は複数の物理行）
    public sealed class Rec
    {
        public string[] F;          // 現在の値
        public string[] Orig;       // ファイルの値（null = 新しい行）
        public int RawStart = -1;   // 元のテキストの中の位置（変更していない行は、そのまま書き出す）
        public int RawLen;
        public byte Term;           // 元の行末: 0 なし / 1 LF / 2 CRLF / 3 CR
        public int Line;            // 元のファイルの開始行（1 から。0 = 新しい行）
        public byte Err;            // 読み込み時の引用符の誤り（1 = 誤り / 2 = 閉じていない）
        public byte Flags;          // bit 0: 元のテキスト内に改行を含む（複数物理行）

        public Rec(string[] f) { F = f; }
        public string Get(int c) { return (c >= 0 && c < F.Length) ? F[c] : null; }
        public bool Changed
        {
            get
            {
                if (Orig == null) return true;
                if (ReferenceEquals(F, Orig)) return false;
                if (F.Length != Orig.Length) return true;
                for (int i = 0; i < F.Length; i++) if (!string.Equals(F[i], Orig[i])) return true;
                return false;
            }
        }
        public bool CellChanged(int c)
        {
            if (Orig == null) return true;
            if (ReferenceEquals(F, Orig)) return false;
            string a = (c < Orig.Length) ? Orig[c] : null;
            string b = (c < F.Length) ? F[c] : null;
            return !string.Equals(a, b);
        }
    }

    public sealed class DocChange : EventArgs
    {
        public bool Structural;
        public bool ColumnCountChanged;
        public int Rec = -1;
        public int Col = -1;
        public string Label = "";
    }

    // ------------------------------------------------------------------ 元に戻す / やり直しの操作
    public abstract class Op
    {
        public string Label = "";
        public int FocusRec = -1;
        public int FocusCol = -1;
        public abstract void Undo(CsvDoc d);
        public abstract void Redo(CsvDoc d);
        public virtual bool Structural { get { return false; } }
    }
    sealed class FieldsOp : Op
    {
        public Rec R; public string[] Before; public string[] After;
        public override void Undo(CsvDoc d) { R.F = Before; }
        public override void Redo(CsvDoc d) { R.F = After; }
    }
    sealed class BulkFieldsOp : Op
    {
        public Rec[] Recs; public string[][] Before; public string[][] After;
        public override void Undo(CsvDoc d) { for (int i = 0; i < Recs.Length; i++) Recs[i].F = Before[i]; }
        public override void Redo(CsvDoc d) { for (int i = 0; i < Recs.Length; i++) Recs[i].F = After[i]; }
    }
    sealed class RawOp : Op
    {
        // 変更していない行を、元のテキストではなく正しい形式で書き直す（修正案「書き直す」）
        public Rec R; public int Start; public string Src;
        public override void Undo(CsvDoc d) { if (ReferenceEquals(d.Source, Src)) R.RawStart = Start; }
        public override void Redo(CsvDoc d) { R.RawStart = -1; }
    }
    sealed class InsertOp : Op
    {
        public int Index; public List<Rec> Items;
        public override void Undo(CsvDoc d) { d.Recs.RemoveRange(Index, Items.Count); }
        public override void Redo(CsvDoc d) { d.Recs.InsertRange(Index, Items); }
        public override bool Structural { get { return true; } }
    }
    sealed class DeleteOp : Op
    {
        public int[] Idx; public Rec[] Items;   // Idx は昇順
        public override void Redo(CsvDoc d)
        {
            HashSet<Rec> del = new HashSet<Rec>(Items);
            d.Recs.RemoveAll(r => del.Contains(r));
        }
        public override void Undo(CsvDoc d)
        {
            List<Rec> res = new List<Rec>(d.Recs.Count + Items.Length);
            int p = 0, k = 0, total = d.Recs.Count + Items.Length;
            for (int t = 0; t < total; t++)
            {
                if (k < Idx.Length && Idx[k] == t) res.Add(Items[k++]);
                else res.Add(d.Recs[p++]);
            }
            d.Recs.Clear();
            d.Recs.AddRange(res);
        }
        public override bool Structural { get { return true; } }
    }
    sealed class MoveOp : Op
    {
        public int Start, Count, Delta;
        static void Move(CsvDoc d, int start, int count, int delta)
        {
            List<Rec> block = d.Recs.GetRange(start, count);
            d.Recs.RemoveRange(start, count);
            d.Recs.InsertRange(start + delta, block);
        }
        public override void Redo(CsvDoc d) { Move(d, Start, Count, Delta); }
        public override void Undo(CsvDoc d) { Move(d, Start + Delta, Count, -Delta); }
        public override bool Structural { get { return true; } }
    }
    sealed class MultiOp : Op
    {
        public List<Op> Ops = new List<Op>();
        public override void Undo(CsvDoc d) { for (int i = Ops.Count - 1; i >= 0; i--) Ops[i].Undo(d); }
        public override void Redo(CsvDoc d) { for (int i = 0; i < Ops.Count; i++) Ops[i].Redo(d); }
        public override bool Structural { get { foreach (Op o in Ops) if (o.Structural) return true; return false; } }
    }
    public sealed class UpdatePreviewInfo
    {
        public int TotalCount;
        public int EligibleCount;
        public int SkippedCount;
        public bool HasGap;
        public int[] SampleRecs = new int[0];
        public int[] SampleGenIdx = new int[0];
        public bool[] SampleSkipped = new bool[0];
    }

    // ------------------------------------------------------------------ 書き出し結果
    public sealed class Output
    {
        public string Text;
        public int[] RecStart;   // 各件の開始位置（文字）
        public int[] RecLen;     // 各件の長さ（行末を除く）
        public byte[] RecTerm;   // 各件の行末
        public int[] RecLine;    // 各件の開始行（1 から）
        public byte[] Bytes;
        public string EncKey;
        public List<int> BadChars = new List<int>();  // 保存する文字コードで表せない文字の位置
        public int BadCount;

        public int RecAtChar(int pos)
        {
            int lo = 0, hi = RecStart.Length - 1, ans = -1;
            while (lo <= hi) { int m = (lo + hi) >> 1; if (RecStart[m] <= pos) { ans = m; lo = m + 1; } else hi = m - 1; }
            return ans;
        }
        public int RecAtLine(int line)
        {
            int lo = 0, hi = RecLine.Length - 1, ans = -1;
            while (lo <= hi) { int m = (lo + hi) >> 1; if (RecLine[m] <= line) { ans = m; lo = m + 1; } else hi = m - 1; }
            return ans;
        }
    }

    // ------------------------------------------------------------------ 文書（ファイル 1 つ分）
    public sealed class CsvDoc
    {
        public readonly List<Rec> Recs = new List<Rec>();
        public string Source = "";          // 読み込んだ（保存した）テキスト
        public string SrcDelim = ",";       // Source の区切り文字（実際の文字）
        public bool SrcQuoted = true;
        public ReadSettings S = new ReadSettings();
        public string Newline = "\r\n";     // 多い方の改行
        public bool TrailingNewline = true;
        public bool QuoteAll;               // すべての値を "..." で囲む形式
        public int ColumnCount;
        public string Path;
        public string EncKey = "UTF-8";     // 読み込んだファイルの文字コード
        public string SaveEncKey;           // 保存する文字コード（null = 読み込んだときと同じ）
        public string NewlineMode = "keep"; // keep / CRLF / LF
        public string DecodeWarning;
        public bool ReadOnly;
        public string HeaderError;
        public event EventHandler<DocChange> Changed;

        readonly List<Op> undo = new List<Op>();
        readonly List<Op> redo = new List<Op>();
        Op savedTop;
        bool savedEvicted;
        MultiOp batch;
        int batchDepth;
        string[] varCache;
        int changedCountCache = -1;
        public const int UndoLimit = 500;

        public int HeaderOffset { get { return (S.HasHeader && Recs.Count > 0) ? 1 : 0; } }
        public int DataCount { get { return Recs.Count - HeaderOffset; } }
        public bool SameFormat { get { return SrcDelim == S.DelimText && SrcQuoted == S.Quoted; } }
        public string EffectiveSaveEnc { get { return string.IsNullOrEmpty(SaveEncKey) ? EncKey : SaveEncKey; } }
        public bool CanUndo { get { return undo.Count > 0; } }
        public bool CanRedo { get { return redo.Count > 0; } }
        public string UndoLabel { get { return undo.Count > 0 ? undo[undo.Count - 1].Label : ""; } }
        public string RedoLabel { get { return redo.Count > 0 ? redo[redo.Count - 1].Label : ""; } }
        public bool Dirty { get { Op top = undo.Count > 0 ? undo[undo.Count - 1] : null; return savedEvicted || !ReferenceEquals(top, savedTop); } }
        public void MarkDirty() { savedTop = new MultiOp(); }

        // ---------------------------------------------------------- 読み込み
        public void Load(string text, Action<int> progress)
        {
            Load(text, progress, null);
        }
        public void Load(string text, Action<int> progress, Func<bool> isCancelled)
        {
            Source = text ?? "";
            SrcDelim = S.DelimText;
            SrcQuoted = S.Quoted;
            Recs.Clear(); undo.Clear(); redo.Clear(); savedTop = null; savedEvicted = false; varCache = null; changedCountCache = 0;
            int[] terms = new int[4];
            int quotedFields = 0, fields = 0;
            if (S.Quoted) Codec.ParseQuoted(Source, S.DelimChar, Recs, progress, terms, ref quotedFields, ref fields, isCancelled);
            else Codec.ParsePlain(Source, S.DelimText, Recs, progress, terms, isCancelled);
            if (isCancelled != null && isCancelled()) return;
            for (int i = 0; i < Recs.Count; i++) Recs[i].Orig = Recs[i].F;
            if (terms[1] > terms[2] && terms[1] >= terms[3]) Newline = "\n";
            else if (terms[3] > terms[2] && terms[3] > terms[1]) Newline = "\r";
            else Newline = "\r\n";
            TrailingNewline = Recs.Count == 0 || Recs[Recs.Count - 1].Term != 0;
            QuoteAll = fields >= 4 && quotedFields * 10 >= fields * 9;
            RecomputeColumns();
        }
        public void InitNew(string[] names, int rows)
        {
            Source = ""; SrcDelim = S.DelimText; SrcQuoted = S.Quoted;
            Recs.Clear(); undo.Clear(); redo.Clear(); savedEvicted = false; varCache = null;
            Newline = "\r\n"; TrailingNewline = true;
            if (S.HasHeader) Recs.Add(new Rec((string[])names.Clone()));
            for (int i = 0; i < rows; i++) { string[] f = new string[Math.Max(1, names.Length)]; for (int k = 0; k < f.Length; k++) f[k] = ""; Recs.Add(new Rec(f)); }
            changedCountCache = Recs.Count;
            RecomputeColumns();
            savedTop = new MultiOp();   // 未保存
        }

        public void RecomputeColumns()
        {
            int m = 0;
            for (int i = 0; i < Recs.Count; i++) { int n = Recs[i].F.Length; if (n > m) m = n; }
            ColumnCount = m;
        }

        // ---------------------------------------------------------- 変数名（JMeter が使う名前）
        public string[] VarNames { get { if (varCache == null) varCache = ComputeVarNames(); return varCache; } }
        public void InvalidateNames() { varCache = null; }
        string[] ComputeVarNames()
        {
            HeaderError = null;
            if (!S.NamesFromHeader) return Jm.SplitNames(S.VariableNames);
            if (Recs.Count == 0) return new string[0];
            Rec h = Recs[0];
            string body = Body(h);
            int nl = body.IndexOfAny(new char[] { '\r', '\n' });
            if (nl >= 0) body = body.Substring(0, nl);
            int k = 0;
            string err;
            string[] f = Jm.CsvRead(body, ref k, S.DelimChar, out err);
            if (f == null) { HeaderError = err; f = h.F; }
            string[] res = new string[f.Length];
            for (int i = 0; i < f.Length; i++) res[i] = Jm.JavaTrim(f[i] ?? "");
            return res;
        }
        public int ExpectedColumns { get { int n = VarNames.Length; return n > 0 ? n : Math.Max(1, ColumnCount); } }

        // ---------------------------------------------------------- 書き出し
        public bool UsesRaw(Rec r) { return r.RawStart >= 0 && SameFormat && !r.Changed; }
        public string Body(Rec r) { return UsesRaw(r) ? Source.Substring(r.RawStart, r.RawLen) : Serialize(r); }
        public string Serialize(Rec r)
        {
            string[] f = r.F;
            if (!S.Quoted) return string.Join(S.DelimText, f);
            if (f.Length == 0) return "";
            if (f.Length == 1 && f[0].Length == 0) return "\"\"";
            StringBuilder sb = new StringBuilder();
            int dummy;
            AppendSerialized(sb, r, out dummy);
            return sb.ToString();
        }
        void AppendSerialized(StringBuilder sb, Rec r, out int internalBreaks)
        {
            internalBreaks = 0;
            string[] f = r.F;
            if (!S.Quoted)
            {
                string dt = S.DelimText;
                for (int k = 0; k < f.Length; k++)
                {
                    if (k > 0) sb.Append(dt);
                    string v = f[k] ?? "";
                    sb.Append(v);
                    if (v.IndexOf('\n') >= 0 || v.IndexOf('\r') >= 0) internalBreaks += Jm.Breaks(v, 0, v.Length);
                }
                return;
            }
            if (f.Length == 0) return;
            if (f.Length == 1 && f[0].Length == 0) { sb.Append("\"\""); return; }
            char dc = S.DelimChar;
            for (int k = 0; k < f.Length; k++)
            {
                if (k > 0) sb.Append(dc);
                string v = f[k] ?? "";
                bool hasQ, hasBrk, needQ = QuoteAll;
                ScanField(v, dc, out hasQ, out hasBrk, ref needQ);
                if (hasBrk) internalBreaks += Jm.Breaks(v, 0, v.Length);
                if (needQ)
                {
                    sb.Append('"');
                    if (!hasQ) sb.Append(v);
                    else
                    {
                        int p = 0;
                        while (true)
                        {
                            int q = v.IndexOf('"', p);
                            if (q < 0) { sb.Append(v, p, v.Length - p); break; }
                            sb.Append(v, p, q - p).Append("\"\"");
                            p = q + 1;
                        }
                    }
                    sb.Append('"');
                }
                else sb.Append(v);
            }
        }
        static void ScanField(string v, char dc, out bool hasQ, out bool hasBrk, ref bool needQ)
        {
            hasQ = false; hasBrk = false;
            int len = v.Length;
            for (int i = 0; i < len; i++)
            {
                char c = v[i];
                if (c == '"') { hasQ = true; needQ = true; }
                else if (c == '\r' || c == '\n') { hasBrk = true; needQ = true; }
                else if (c == dc) needQ = true;
            }
        }
        public Output Build() { return Build(true, null, null); }
        public Output Build(bool buildBytes, Action<int> progress, Func<bool> isCancelled)
        {
            int n = Recs.Count;
            Output o = new Output();
            o.RecStart = new int[n]; o.RecLen = new int[n]; o.RecTerm = new byte[n]; o.RecLine = new int[n];

            // 未変更かつ元のテキストと完全に一致する場合は StringBuilder 構築・改行再走査を省略
            bool exactSource = SameFormat && NewlineMode == "keep";
            if (exactSource)
            {
                int pos = 0;
                for (int i = 0; i < n; i++)
                {
                    Rec r = Recs[i];
                    if (r.RawStart != pos || r.Changed) { exactSource = false; break; }
                    pos += r.RawLen;
                    if (i < n - 1 || TrailingNewline)
                    {
                        if (r.Term == 0) { exactSource = false; break; }
                        pos += (r.Term == 2) ? 2 : 1;
                    }
                    else if (r.Term != 0) { exactSource = false; break; }
                }
                if (pos != Source.Length) exactSource = false;
            }

            if (exactSource)
            {
                o.Text = Source;
                for (int i = 0; i < n; i++)
                {
                    Rec r = Recs[i];
                    o.RecStart[i] = r.RawStart;
                    o.RecLen[i] = r.RawLen;
                    o.RecTerm[i] = r.Term;
                    o.RecLine[i] = r.Line;
                }
                if (progress != null) progress(60);
            }
            else
            {
                string nl = NewlineMode == "LF" ? "\n" : (NewlineMode == "CRLF" ? "\r\n" : Newline);
                byte nlTerm = (byte)(nl == "\n" ? 1 : (nl == "\r" ? 3 : 2));
                int estCap = Math.Max(Source.Length + 1024, n * 16 + 1024);
                StringBuilder sb = new StringBuilder(estCap);
                int line = 1;
                int reportStep = Math.Max(4096, n / 20);
                for (int i = 0; i < n; i++)
                {
                    if ((i & 4095) == 0)
                    {
                        if (isCancelled != null && isCancelled()) return null;
                        if (progress != null && i > 0 && (i % reportStep) < 4096) progress((int)(i * 60L / Math.Max(1, n)));
                    }
                    Rec r = Recs[i];
                    int recStart = sb.Length;
                    o.RecStart[i] = recStart;
                    o.RecLine[i] = line;
                    bool raw = UsesRaw(r);
                    int bodyBreaks = 0;
                    if (raw)
                    {
                        sb.Append(Source, r.RawStart, r.RawLen);
                        if ((r.Flags & 1) != 0) bodyBreaks = Jm.Breaks(Source, r.RawStart, r.RawStart + r.RawLen);
                    }
                    else
                    {
                        AppendSerialized(sb, r, out bodyBreaks);
                    }
                    int bodyEnd = sb.Length;
                    o.RecLen[i] = bodyEnd - recStart;
                    line += bodyBreaks;
                    if (i < n - 1 || TrailingNewline)
                    {
                        byte t = nlTerm;
                        if (NewlineMode == "keep" && raw && r.Term != 0) t = r.Term;
                        bool mergedCrLf = (t == 1 && bodyEnd > recStart && sb[bodyEnd - 1] == '\r');
                        sb.Append(t == 1 ? "\n" : (t == 3 ? "\r" : "\r\n"));
                        o.RecTerm[i] = t;
                        if (!mergedCrLf) line++;
                    }
                }
                o.Text = sb.ToString();
                if (progress != null) progress(65);
            }
            if (isCancelled != null && isCancelled()) return null;
            o.EncKey = EffectiveSaveEnc;
            if (buildBytes) o.Bytes = Codec.Encode(o.Text, o.EncKey, o.BadChars, out o.BadCount);
            else { o.Bytes = null; Codec.CheckEncodable(o.Text, o.EncKey, o.BadChars, out o.BadCount); }
            if (progress != null) progress(100);
            return o;
        }
        public void AfterSave(Output o, string path)
        {
            bool wasSameFormat = SameFormat;
            Source = o.Text; SrcDelim = S.DelimText; SrcQuoted = S.Quoted;
            int n = Recs.Count;
            for (int i = 0; i < n; i++)
            {
                Rec r = Recs[i];
                bool wasRaw = wasSameFormat && r.RawStart >= 0 && !r.Changed;
                r.Orig = r.F;
                r.RawStart = o.RecStart[i]; r.RawLen = o.RecLen[i]; r.Term = o.RecTerm[i]; r.Line = o.RecLine[i];
                if (i + 1 < n)
                {
                    int delta = o.RecLine[i + 1] - o.RecLine[i];
                    int expected = r.Term != 0 ? 1 : 0;
                    r.Flags = (byte)(delta > expected ? 1 : 0);
                }
                else
                {
                    bool ml = false;
                    int end = r.RawStart + r.RawLen;
                    for (int p = r.RawStart; p < end; p++) { char ch = Source[p]; if (ch == '\n' || ch == '\r') { ml = true; break; } }
                    r.Flags = (byte)(ml ? 1 : 0);
                }
                if (!wasRaw) r.Err = 0;
            }
            changedCountCache = 0;
            if (n > 0) TrailingNewline = Recs[n - 1].Term != 0;
            ForgetDetached();
            EncKey = o.EncKey; SaveEncKey = null;
            if (NewlineMode == "LF") Newline = "\n"; else if (NewlineMode == "CRLF") Newline = "\r\n";
            NewlineMode = "keep";
            DecodeWarning = null;
            Path = path;
            savedTop = undo.Count > 0 ? undo[undo.Count - 1] : null;
            savedEvicted = false;
            Raise(null, false);
        }

        // 保存した後: 履歴（元に戻す / やり直し）の中だけにある行は、保存したファイルに無いため「新しい行」として扱う
        // （元のテキストの位置は、前のファイルを指したままになっているため使わない）
        void ForgetDetached()
        {
            if (undo.Count == 0 && redo.Count == 0) return;
            bool hasInsertOrDelete = false;
            Stack<Op> scan = new Stack<Op>();
            for (int i = 0; i < undo.Count; i++) scan.Push(undo[i]);
            for (int i = 0; i < redo.Count; i++) scan.Push(redo[i]);
            while (scan.Count > 0)
            {
                Op op = scan.Pop();
                MultiOp m = op as MultiOp;
                if (m != null) { for (int i = 0; i < m.Ops.Count; i++) scan.Push(m.Ops[i]); continue; }
                if (op is InsertOp || op is DeleteOp) { hasInsertOrDelete = true; break; }
            }
            if (!hasInsertOrDelete) return;
            HashSet<Rec> live = new HashSet<Rec>(Recs);
            Stack<Op> st = new Stack<Op>();
            for (int i = 0; i < undo.Count; i++) st.Push(undo[i]);
            for (int i = 0; i < redo.Count; i++) st.Push(redo[i]);
            while (st.Count > 0)
            {
                Op op = st.Pop();
                MultiOp m = op as MultiOp;
                if (m != null) { for (int i = 0; i < m.Ops.Count; i++) st.Push(m.Ops[i]); continue; }
                FieldsOp fo = op as FieldsOp;
                if (fo != null) { if (!live.Contains(fo.R)) { fo.R.Orig = null; fo.R.RawStart = -1; fo.R.Line = 0; fo.R.Err = 0; } continue; }
                RawOp ro = op as RawOp;
                if (ro != null) { if (!live.Contains(ro.R)) { ro.R.Orig = null; ro.R.RawStart = -1; ro.R.Line = 0; ro.R.Err = 0; } continue; }
                BulkFieldsOp bf = op as BulkFieldsOp;
                if (bf != null)
                {
                    for (int i = 0; i < bf.Recs.Length; i++) { Rec r = bf.Recs[i]; if (!live.Contains(r)) { r.Orig = null; r.RawStart = -1; r.Line = 0; r.Err = 0; } }
                    continue;
                }
                InsertOp ins = op as InsertOp;
                if (ins != null)
                {
                    for (int i = 0; i < ins.Items.Count; i++) { Rec r = ins.Items[i]; if (!live.Contains(r)) { r.Orig = null; r.RawStart = -1; r.Line = 0; r.Err = 0; } }
                    continue;
                }
                DeleteOp del = op as DeleteOp;
                if (del != null)
                {
                    for (int i = 0; i < del.Items.Length; i++) { Rec r = del.Items[i]; if (!live.Contains(r)) { r.Orig = null; r.RawStart = -1; r.Line = 0; r.Err = 0; } }
                }
            }
        }

        // ---------------------------------------------------------- 行の状態
        public bool IsBlank(Rec r)
        {
            if (r.F.Length == 0) return true;
            if (r.F.Length == 1 && r.F[0].Length == 0)
            {
                if (!S.Quoted) return true;
                return UsesRaw(r) && r.RawLen == 0;
            }
            return false;
        }
        public bool HasSpecial(string v)
        {
            if (S.Quoted) return false;
            return v.IndexOf('\r') >= 0 || v.IndexOf('\n') >= 0 || v.IndexOf(S.DelimText, StringComparison.Ordinal) >= 0;
        }
        // 0 なし / 1 空行 / 2 列が足りない / 3 列が多い / 4 引用符の誤り / 5 区切り文字・改行を含む値（引用符なし）
        public int RowProblem(Rec r)
        {
            return RowProblem(r, VarNames.Length);
        }
        int RowProblem(Rec r, int nv)
        {
            if (r.Err != 0 && UsesRaw(r)) return 4;
            if (IsBlank(r)) return nv <= 1 && S.Quoted ? 0 : 1;
            if (!S.Quoted) for (int k = 0; k < r.F.Length; k++) if (HasSpecial(r.F[k])) return 5;
            if (nv > 0)
            {
                if (r.F.Length < nv) return 2;
                if (r.F.Length > nv) return 3;
            }
            return 0;
        }
        public string RowProblemText(Rec r)
        {
            int n = VarNames.Length;
            switch (RowProblem(r, n))
            {
                case 1: return "空行です（JMeter は 1 回分のデータとして読み、変数の値が <EOF> や空になります）";
                case 2: return "列が足りません（" + r.F.Length + " 列 / 変数 " + n + " 個）。足りない列の変数は前の行の値のままになります";
                case 3: return "列が多すぎます（" + r.F.Length + " 列 / 変数 " + n + " 個）。余分な列は読まれません";
                case 4: return "引用符（\"）の使い方が正しくないため、JMeter はこの行を読めません";
                case 5: return "改行・区切り文字を含む値があります（引用符を解釈しない設定では、列や行がずれて読まれます）";
            }
            return "";
        }
        // 項目の状態（level: 0 情報 / 1 注意 / 2 誤り）
        public string FieldStatus(int rec, int c, out int level)
        {
            level = -1;
            if (rec < 0 || rec >= Recs.Count) return "";
            Rec r = Recs[rec];
            string[] names = VarNames;
            List<string> parts = new List<string>();
            bool header = rec < HeaderOffset;
            if (!header && names.Length > 0 && c >= names.Length) { parts.Add("変数なし（読まれない列）"); level = Math.Max(level, 1); }
            string v = r.Get(c);
            if (v == null)
            {
                if (!header && c < names.Length) { parts.Add("列なし（前の行の値のまま）"); level = 2; }
                else if (header) { parts.Add("列なし"); level = Math.Max(level, 1); }
            }
            else
            {
                if (HasSpecial(v)) { parts.Add("改行・区切り文字を含む"); level = 2; }
                else if (v.IndexOf('\n') >= 0 || v.IndexOf('\r') >= 0) { parts.Add("改行を含む"); level = Math.Max(level, 0); }
                if (v.Length > 0 && (IsSpace(v[0]) || IsSpace(v[v.Length - 1]))) { parts.Add("前後に空白"); level = Math.Max(level, 0); }
                if (!header && Json.LooksLike(v) && v.IndexOf("${", StringComparison.Ordinal) < 0 && Json.Check(v) >= 0) { parts.Add("JSON の形式の誤り"); level = Math.Max(level, 1); }
                if (r.CellChanged(c)) { parts.Add("変更あり"); level = Math.Max(level, 0); }
            }
            return string.Join("・", parts.ToArray());
        }
        public static bool IsSpace(char c) { return c == ' ' || c == '\t' || c == '　'; }

        // 元のファイルの行番号 → 件（その行を含む件。見つからない場合は -1）
        public int FindRecByLine(int line)
        {
            int best = -1, bestLine = 0;
            for (int i = 0; i < Recs.Count; i++)
            {
                Rec r = Recs[i];
                if (r.Orig == null || r.Line <= 0) continue;
                if (r.Line == line) return i;
                if (r.Line < line && r.Line > bestLine) { best = i; bestLine = r.Line; }
            }
            return best;
        }
        public int ProblemRowCount()
        {
            int n = 0, nv = VarNames.Length;
            for (int i = HeaderOffset; i < Recs.Count; i++) if (RowProblem(Recs[i], nv) != 0) n++;
            return n;
        }
        public int ChangedCount()
        {
            if (changedCountCache >= 0) return changedCountCache;
            int n = 0;
            for (int i = 0; i < Recs.Count; i++) if (Recs[i].Changed) n++;
            changedCountCache = n;
            return n;
        }

        // ---------------------------------------------------------- 編集
        void ApplyOpWithCache(Op op, bool isUndo)
        {
            if (changedCountCache >= 0)
            {
                FieldsOp fo = op as FieldsOp;
                if (fo != null)
                {
                    bool before = fo.R.Changed;
                    if (isUndo) fo.Undo(this); else fo.Redo(this);
                    bool after = fo.R.Changed;
                    if (before != after) changedCountCache += after ? 1 : -1;
                    return;
                }
                RawOp ro = op as RawOp;
                if (ro != null) { if (isUndo) ro.Undo(this); else ro.Redo(this); return; }
                MoveOp mo = op as MoveOp;
                if (mo != null) { if (isUndo) mo.Undo(this); else mo.Redo(this); return; }
                InsertOp ins = op as InsertOp;
                if (ins != null)
                {
                    int delta = 0;
                    for (int i = 0; i < ins.Items.Count; i++) if (ins.Items[i].Changed) delta++;
                    if (isUndo) { ins.Undo(this); changedCountCache -= delta; }
                    else { ins.Redo(this); changedCountCache += delta; }
                    return;
                }
                changedCountCache = -1;
            }
            if (isUndo) op.Undo(this); else op.Redo(this);
        }
        void UpdateColumnsForOp(Op op, bool isUndo)
        {
            if (op == null) { RecomputeColumns(); return; }
            if (op is RawOp || op is MoveOp) return;
            FieldsOp fo = op as FieldsOp;
            if (fo != null)
            {
                int oldLen = isUndo ? fo.After.Length : fo.Before.Length;
                int newLen = isUndo ? fo.Before.Length : fo.After.Length;
                if (newLen > ColumnCount) ColumnCount = newLen;
                else if (oldLen == ColumnCount && newLen < ColumnCount) RecomputeColumns();
                return;
            }
            BulkFieldsOp bf = op as BulkFieldsOp;
            if (bf != null)
            {
                bool shrankMax = false;
                int curMax = ColumnCount;
                for (int i = 0; i < bf.Recs.Length; i++)
                {
                    int oldLen = isUndo ? bf.After[i].Length : bf.Before[i].Length;
                    int newLen = isUndo ? bf.Before[i].Length : bf.After[i].Length;
                    if (newLen > ColumnCount) ColumnCount = newLen;
                    if (oldLen == curMax && newLen < curMax) shrankMax = true;
                }
                if (shrankMax && ColumnCount == curMax) RecomputeColumns();
                return;
            }
            InsertOp ins = op as InsertOp;
            if (ins != null)
            {
                if (!isUndo)
                {
                    for (int i = 0; i < ins.Items.Count; i++) { int len = ins.Items[i].F.Length; if (len > ColumnCount) ColumnCount = len; }
                    return;
                }
                for (int i = 0; i < ins.Items.Count; i++) if (ins.Items[i].F.Length >= ColumnCount) { RecomputeColumns(); return; }
                return;
            }
            DeleteOp del = op as DeleteOp;
            if (del != null)
            {
                if (isUndo)
                {
                    for (int i = 0; i < del.Items.Length; i++) { int len = del.Items[i].F.Length; if (len > ColumnCount) ColumnCount = len; }
                    return;
                }
                for (int i = 0; i < del.Items.Length; i++) if (del.Items[i].F.Length >= ColumnCount) { RecomputeColumns(); return; }
                return;
            }
            RecomputeColumns();
        }
        void Do(Op op)
        {
            ApplyOpWithCache(op, false);
            if (batch != null) { batch.Ops.Add(op); return; }
            Push(op);
            Raise(op, false);
        }
        void Push(Op op)
        {
            undo.Add(op);
            if (undo.Count > UndoLimit)
            {
                if (savedTop == null || ReferenceEquals(undo[0], savedTop)) { savedEvicted = true; savedTop = null; }
                undo.RemoveAt(0);
            }
            redo.Clear();
        }
        public void BeginBatch(string label)
        {
            if (batchDepth++ == 0) batch = new MultiOp { Label = label };
        }
        public void EndBatch()
        {
            if (batchDepth == 0) return;
            if (--batchDepth > 0) return;
            MultiOp b = batch;
            batch = null;
            if (b.Ops.Count == 0) return;
            if (b.Ops.Count == 1)
            {
                Op single = b.Ops[0];
                if (!string.IsNullOrEmpty(b.Label)) single.Label = b.Label;
                Push(single);
                Raise(single, false);
                return;
            }
            b.FocusRec = b.Ops[0].FocusRec; b.FocusCol = b.Ops[0].FocusCol;
            foreach (Op x in b.Ops) if (x.FocusRec >= 0) { b.FocusRec = x.FocusRec; b.FocusCol = x.FocusCol; break; }
            Push(b);
            Raise(b, false);
        }
        void Raise(Op op, bool isUndo)
        {
            varCache = null;
            int before = ColumnCount;
            UpdateColumnsForOp(op, isUndo);
            EventHandler<DocChange> h = Changed;
            if (h == null) return;
            DocChange e = new DocChange();
            if (op != null) { e.Structural = op.Structural; e.Rec = op.FocusRec; e.Col = op.FocusCol; e.Label = op.Label; }
            e.ColumnCountChanged = before != ColumnCount;
            h(this, e);
        }
        public void RaiseRefresh() { changedCountCache = -1; Raise(null, false); }
        public int[] Undo()
        {
            if (ReadOnly || undo.Count == 0) return null;
            Op op = undo[undo.Count - 1];
            undo.RemoveAt(undo.Count - 1);
            ApplyOpWithCache(op, true);
            redo.Add(op);
            Raise(op, true);
            return new int[] { op.FocusRec, op.FocusCol };
        }
        public int[] Redo()
        {
            if (ReadOnly || redo.Count == 0) return null;
            Op op = redo[redo.Count - 1];
            redo.RemoveAt(redo.Count - 1);
            ApplyOpWithCache(op, false);
            undo.Add(op);
            Raise(op, false);
            return new int[] { op.FocusRec, op.FocusCol };
        }

        static string[] WithCell(string[] f, int col, string v)
        {
            int n = Math.Max(f.Length, col + 1);
            string[] a = new string[n];
            Array.Copy(f, a, f.Length);
            for (int i = f.Length; i < n; i++) a[i] = "";
            a[col] = v;
            return a;
        }
        public bool SetCell(int rec, int col, string value)
        {
            if (ReadOnly || rec < 0 || rec >= Recs.Count || col < 0) return false;
            if (value == null) value = "";
            Rec r = Recs[rec];
            if (col < r.F.Length) { if (string.Equals(r.F[col], value)) return false; }
            else if (value.Length == 0) return false;
            Do(new FieldsOp { R = r, Before = r.F, After = WithCell(r.F, col, value), Label = "セルの編集", FocusRec = rec, FocusCol = col });
            return true;
        }
        public bool SetFields(int rec, string[] f, string label, int focusCol)
        {
            if (ReadOnly || rec < 0 || rec >= Recs.Count) return false;
            Rec r = Recs[rec];
            bool same = r.F.Length == f.Length;
            if (same) for (int i = 0; i < f.Length; i++) if (!string.Equals(r.F[i], f[i])) { same = false; break; }
            if (same) return false;
            Do(new FieldsOp { R = r, Before = r.F, After = f, Label = label, FocusRec = rec, FocusCol = focusCol });
            return true;
        }
        public void ApplyBulkFields(List<Rec> recs, List<string[]> after, string label, int focusRec, int focusCol)
        {
            if (ReadOnly || recs == null || recs.Count == 0) return;
            int m = recs.Count;
            Rec[] ra = new Rec[m];
            string[][] bef = new string[m][];
            string[][] aft = new string[m][];
            for (int i = 0; i < m; i++) { ra[i] = recs[i]; bef[i] = recs[i].F; aft[i] = after[i]; }
            Do(new BulkFieldsOp { Recs = ra, Before = bef, After = aft, Label = label, FocusRec = focusRec, FocusCol = focusCol });
        }
        public string[] NewRowFields()
        {
            int n = ExpectedColumns;
            string[] f = new string[n];
            for (int i = 0; i < n; i++) f[i] = "";
            return f;
        }
        public void InsertRecs(int index, List<string[]> rows, string label, int focusCol)
        {
            if (ReadOnly || rows.Count == 0) return;
            if (index < HeaderOffset) index = HeaderOffset;
            if (index > Recs.Count) index = Recs.Count;
            List<Rec> items = new List<Rec>(rows.Count);
            for (int i = 0; i < rows.Count; i++) items.Add(new Rec(rows[i]));
            Do(new InsertOp { Index = index, Items = items, Label = label, FocusRec = index, FocusCol = focusCol });
        }
        public void DeleteRecs(List<int> idx, string label)
        {
            if (ReadOnly || idx == null || idx.Count == 0) return;
            int off = HeaderOffset, cnt = Recs.Count;
            List<int> valid = new List<int>(idx.Count);
            for (int i = 0; i < idx.Count; i++) { int v = idx[i]; if (v >= off && v < cnt) valid.Add(v); }
            if (valid.Count == 0) return;
            valid.Sort();
            int uniq = 1;
            for (int i = 1; i < valid.Count; i++) if (valid[i] != valid[uniq - 1]) valid[uniq++] = valid[i];
            int[] a = new int[uniq];
            Rec[] items = new Rec[uniq];
            for (int k = 0; k < uniq; k++) { int r = valid[k]; a[k] = r; items[k] = Recs[r]; }
            Do(new DeleteOp { Idx = a, Items = items, Label = label, FocusRec = a[0], FocusCol = -1 });
        }
        public bool MoveRecs(int start, int count, int delta)
        {
            if (ReadOnly || count <= 0) return false;
            if (start + delta < HeaderOffset || start + count - 1 + delta >= Recs.Count) return false;
            Do(new MoveOp { Start = start, Count = count, Delta = delta, Label = delta < 0 ? "行を上へ移動" : "行を下へ移動", FocusRec = start + delta, FocusCol = -1 });
            return true;
        }
        public void InsertColumn(int at, string name)
        {
            if (ReadOnly) return;
            int off = HeaderOffset;
            List<Rec> targets = new List<Rec>(Recs.Count);
            List<string[]> after = new List<string[]>(Recs.Count);
            int focusRec = -1;
            for (int i = 0; i < Recs.Count; i++)
            {
                Rec r = Recs[i];
                if (r.F.Length < at) continue;
                string[] a = new string[r.F.Length + 1];
                Array.Copy(r.F, 0, a, 0, at);
                a[at] = (i < off) ? (name ?? "") : "";
                Array.Copy(r.F, at, a, at + 1, r.F.Length - at);
                targets.Add(r); after.Add(a);
                if (i == off) focusRec = i;
            }
            ApplyBulkFields(targets, after, "列の挿入", focusRec, at);
        }
        public void DeleteColumn(int at)
        {
            if (ReadOnly) return;
            int off = HeaderOffset;
            List<Rec> targets = new List<Rec>(Recs.Count);
            List<string[]> after = new List<string[]>(Recs.Count);
            int focusRec = -1;
            for (int i = 0; i < Recs.Count; i++)
            {
                Rec r = Recs[i];
                if (r.F.Length <= at) continue;
                string[] a = new string[r.F.Length - 1];
                Array.Copy(r.F, 0, a, 0, at);
                Array.Copy(r.F, at + 1, a, at, r.F.Length - at - 1);
                targets.Add(r); after.Add(a);
                if (i == off) focusRec = i;
            }
            ApplyBulkFields(targets, after, "列の削除", focusRec, Math.Max(0, at - 1));
        }

        // ---------------------------------------------------------- データの自動追加・列の一括更新
        public List<int> AllDataRecs()
        {
            int off = HeaderOffset;
            int n = Math.Max(0, Recs.Count - off);
            List<int> res = new List<int>(n);
            for (int i = off; i < Recs.Count; i++) res.Add(i);
            return res;
        }
        public List<int> RangeDataRecs(int startRow1, int endRow1)
        {
            List<int> res = new List<int>();
            int dc = DataCount;
            if (dc <= 0) return res;
            int a = startRow1 <= 0 ? 1 : startRow1;
            int b = endRow1 <= 0 ? dc : endRow1;
            if (startRow1 > 0 && endRow1 > 0 && a > b) { int t = a; a = b; b = t; }
            if (a < 1) a = 1;
            if (b > dc) b = dc;
            if (a > b) return res;
            int off = HeaderOffset;
            res.Capacity = b - a + 1;
            for (int r = a; r <= b; r++) res.Add(off + r - 1);
            return res;
        }
        public int CountUpdateEligible(IList<int> recIndices, int col, string updateMode)
        {
            if (recIndices == null || recIndices.Count == 0 || col < 0) return 0;
            string mode = (updateMode ?? "all").Trim().ToLowerInvariant();
            int off = HeaderOffset, cnt = Recs.Count, eligible = 0;
            if (mode == "all")
            {
                for (int i = 0; i < recIndices.Count; i++) { int r = recIndices[i]; if (r >= off && r < cnt) eligible++; }
                return eligible;
            }
            bool wantBlank = mode == "blank";
            for (int i = 0; i < recIndices.Count; i++)
            {
                int r = recIndices[i];
                if (r < off || r >= cnt) continue;
                bool isBlank = string.IsNullOrEmpty(Recs[r].Get(col));
                if (wantBlank ? isBlank : !isBlank) eligible++;
            }
            return eligible;
        }
        public UpdatePreviewInfo BuildUpdatePreview(IList<int> recIndices, int rangeStartRec, int rangeCount, int col, string updateMode)
        {
            UpdatePreviewInfo info = new UpdatePreviewInfo();
            int total = recIndices != null ? recIndices.Count : Math.Max(0, rangeCount);
            info.TotalCount = total;
            if (total == 0 || col < 0) return info;
            string mode = (updateMode ?? "all").Trim().ToLowerInvariant();
            int off = HeaderOffset, cnt = Recs.Count;
            if (mode == "all")
            {
                info.EligibleCount = total;
                info.HasGap = total > 11;
                int sLen = info.HasGap ? 11 : total;
                info.SampleRecs = new int[sLen];
                info.SampleGenIdx = new int[sLen];
                info.SampleSkipped = new bool[sLen];
                if (!info.HasGap)
                {
                    for (int i = 0; i < total; i++) { info.SampleRecs[i] = recIndices != null ? recIndices[i] : (rangeStartRec + i); info.SampleGenIdx[i] = i; }
                }
                else
                {
                    for (int i = 0; i < 8; i++) { info.SampleRecs[i] = recIndices != null ? recIndices[i] : (rangeStartRec + i); info.SampleGenIdx[i] = i; }
                    for (int k = 0; k < 3; k++) { int idx = total - 3 + k; info.SampleRecs[8 + k] = recIndices != null ? recIndices[idx] : (rangeStartRec + idx); info.SampleGenIdx[8 + k] = idx; }
                }
                return info;
            }
            bool wantBlank = mode == "blank";
            int headN = 0;
            int[] hRec = new int[8], hGen = new int[8];
            bool[] hSkip = new bool[8];
            int tailTotal = 0;
            int[] tRec = new int[3], tGen = new int[3];
            bool[] tSkip = new bool[3];
            int eligible = 0, skipped = 0;
            for (int i = 0; i < total; i++)
            {
                int ridx = recIndices != null ? recIndices[i] : (rangeStartRec + i);
                if (ridx < off || ridx >= cnt) continue;
                bool isBlank = string.IsNullOrEmpty(Recs[ridx].Get(col));
                bool skip = wantBlank ? !isBlank : isBlank;
                int gIdx = -1;
                if (skip) skipped++; else { gIdx = eligible; eligible++; }
                if (headN < 8) { hRec[headN] = ridx; hGen[headN] = gIdx; hSkip[headN] = skip; headN++; }
                else
                {
                    int slot = tailTotal % 3;
                    tRec[slot] = ridx; tGen[slot] = gIdx; tSkip[slot] = skip;
                    tailTotal++;
                }
            }
            int tailKeep = Math.Min(3, tailTotal);
            int outLen = headN + tailKeep;
            info.EligibleCount = eligible;
            info.SkippedCount = skipped;
            info.HasGap = (headN + tailTotal) > 11;
            info.SampleRecs = new int[outLen];
            info.SampleGenIdx = new int[outLen];
            info.SampleSkipped = new bool[outLen];
            for (int i = 0; i < headN; i++) { info.SampleRecs[i] = hRec[i]; info.SampleGenIdx[i] = hGen[i]; info.SampleSkipped[i] = hSkip[i]; }
            int tStart = tailTotal >= 3 ? (tailTotal % 3) : 0;
            for (int k = 0; k < tailKeep; k++)
            {
                int slot = (tStart + k) % 3;
                info.SampleRecs[headN + k] = tRec[slot];
                info.SampleGenIdx[headN + k] = tGen[slot];
                info.SampleSkipped[headN + k] = tSkip[slot];
            }
            return info;
        }
        public FillResult AutoAddRows(int insertAt, int col, FillSpec spec, int count, string label)
        {
            FillResult fr = new FillResult();
            if (ReadOnly || col < 0 || count <= 0) return fr;
            string[] values = DataGenerator.Generate(spec, count);
            int width = Math.Max(ExpectedColumns, col + 1);
            List<string[]> rows = new List<string[]>(count + 1);
            bool needHeader = Recs.Count == 0 && S.HasHeader;
            if (needHeader)
            {
                string[] h = new string[width];
                string[] vn = VarNames;
                for (int k = 0; k < width; k++) h[k] = (k < vn.Length && vn[k].Length > 0) ? vn[k] : ("COLUMN" + (k + 1));
                rows.Add(h);
                insertAt = 0;
            }
            else
            {
                if (insertAt < HeaderOffset) insertAt = HeaderOffset;
                if (insertAt > Recs.Count) insertAt = Recs.Count;
            }
            for (int i = 0; i < values.Length; i++)
            {
                string[] f = new string[width];
                for (int k = 0; k < width; k++) f[k] = "";
                f[col] = values[i] ?? "";
                rows.Add(f);
            }
            string lbl = string.IsNullOrEmpty(label) ? ("行の自動追加（" + DataGenerator.Describe(spec) + "）") : label;
            InsertRecs(insertAt, rows, lbl, col);
            int firstData = needHeader ? 1 : insertAt;
            fr.Added = values.Length;
            fr.FirstRec = firstData;
            fr.LastRec = firstData + values.Length - 1;
            return fr;
        }
        public FillResult UpdateColumnValues(IList<int> recIndices, int col, FillSpec spec, string updateMode, string label)
        {
            FillResult fr = new FillResult();
            if (ReadOnly || col < 0 || recIndices == null || recIndices.Count == 0) return fr;
            string mode = (updateMode ?? "all").Trim().ToLowerInvariant();
            int off = HeaderOffset, cnt = Recs.Count;
            List<int> targets = new List<int>(recIndices.Count);
            bool[] seenArr = new bool[cnt];
            for (int i = 0; i < recIndices.Count; i++)
            {
                int rec = recIndices[i];
                if (rec < off || rec >= cnt) continue;
                if (seenArr[rec]) continue;
                seenArr[rec] = true;
                string cur = Recs[rec].Get(col);
                bool isBlank = string.IsNullOrEmpty(cur);
                if (mode == "blank" && !isBlank) { fr.Skipped++; continue; }
                if (mode == "nonblank" && isBlank) { fr.Skipped++; continue; }
                targets.Add(rec);
            }
            if (targets.Count == 0) return fr;
            string[] values = DataGenerator.Generate(spec, targets.Count);
            string lbl = string.IsNullOrEmpty(label) ? ("列の一括更新（" + DataGenerator.Describe(spec) + "）") : label;
            List<Rec> modRecs = new List<Rec>(targets.Count);
            List<string[]> modAfter = new List<string[]>(targets.Count);
            for (int i = 0; i < targets.Count; i++)
            {
                int rec = targets[i];
                Rec r = Recs[rec];
                string val = values[i] ?? "";
                if (col < r.F.Length && string.Equals(r.F[col], val)) { fr.Unchanged++; continue; }
                modRecs.Add(r);
                modAfter.Add(WithCell(r.F, col, val));
                if (fr.FirstRec < 0) fr.FirstRec = rec;
                fr.LastRec = rec;
                fr.Updated++;
            }
            if (modRecs.Count > 0) ApplyBulkFields(modRecs, modAfter, lbl, fr.FirstRec, col);
            return fr;
        }

        // ---------------------------------------------------------- 絞り込み・検索
        public List<int> Filter(string text, int col, bool matchCase, bool changedOnly, bool problemsOnly, HashSet<Rec> pinned)
        {
            List<int> res = new List<int>();
            StringComparison cmp = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            bool hasText = !string.IsNullOrEmpty(text);
            int textLen = hasText ? text.Length : 0;
            bool anyPinned = pinned != null && pinned.Count > 0;
            int nv = problemsOnly ? VarNames.Length : 0;
            int cnt = Recs.Count;
            for (int i = HeaderOffset; i < cnt; i++)
            {
                Rec r = Recs[i];
                bool ok = true;
                if (changedOnly && !r.Changed) ok = false;
                if (ok && problemsOnly && RowProblem(r, nv) == 0) ok = false;
                if (ok && hasText)
                {
                    ok = false;
                    if (col >= 0)
                    {
                        string v = r.Get(col);
                        ok = v != null && v.Length >= textLen && v.IndexOf(text, cmp) >= 0;
                    }
                    else
                    {
                        string[] f = r.F;
                        for (int k = 0; k < f.Length; k++)
                        {
                            string v = f[k];
                            if (v.Length >= textLen && v.IndexOf(text, cmp) >= 0) { ok = true; break; }
                        }
                    }
                }
                if (ok || (anyPinned && pinned.Contains(r))) res.Add(i);
            }
            return res;
        }
        public static bool Match(string v, string text, bool matchCase, bool whole)
        {
            if (v == null) return false;
            StringComparison cmp = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            if (whole) return v.Length == text.Length && string.Equals(v, text, cmp);
            return v.Length >= text.Length && v.IndexOf(text, cmp) >= 0;
        }
        public static string ReplaceText(string v, string text, string repl, bool matchCase, bool whole, out int count)
        {
            count = 0;
            if (v == null || text.Length == 0) return v;
            StringComparison cmp = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            if (whole) { if (v.Length == text.Length && string.Equals(v, text, cmp)) { count = 1; return repl; } return v; }
            if (v.Length < text.Length) return v;
            StringBuilder sb = null;
            int p = 0;
            while (true)
            {
                int k = v.IndexOf(text, p, cmp);
                if (k < 0) break;
                if (sb == null) sb = new StringBuilder(v.Length);
                sb.Append(v, p, k - p).Append(repl);
                p = k + text.Length;
                count++;
            }
            if (sb == null) return v;
            sb.Append(v, p, v.Length - p);
            return sb.ToString();
        }

        // ---------------------------------------------------------- 列の幅の目安
        public int[] SuggestWidths(int n, int unitPx, int minPx, int maxPx, int padPx)
        {
            int[] w = new int[n];
            string[] names = VarNames;
            for (int c = 0; c < n; c++) w[c] = Units(c < names.Length ? names[c] : "（変数なし）") + 3;
            int count = Recs.Count;
            int step = Math.Max(1, count / 200);
            int seen = 0;
            for (int i = 0; i < count && seen < 300; seen++)
            {
                Rec r = Recs[i];
                for (int c = 0; c < r.F.Length && c < n; c++) { int u = Units(r.F[c]); if (u > w[c]) w[c] = u; }
                i += (seen < 100) ? 1 : step;
            }
            for (int c = 0; c < n; c++) w[c] = Math.Max(minPx, Math.Min(maxPx, w[c] * unitPx + padPx));
            return w;
        }
        static int Units(string s)
        {
            if (s == null) return 0;
            int u = 0, lim = Math.Min(s.Length, 60);
            for (int k = 0; k < lim; k++) u += s[k] < 0x80 ? 1 : 2;
            return u;
        }

        // ---------------------------------------------------------- 修正案の適用（1 回の「元に戻す」で戻せる）
        public int ApplyFixes(IList<string> codes, IList<Issue> issues)
        {
            if (ReadOnly) return 0;
            HashSet<string> want = new HashSet<string>(codes);
            int n = 0;
            int off = HeaderOffset;
            string[] names = VarNames;
            int nv = names.Length;
            BeginBatch("修正案の適用");
            try
            {
                if (want.Contains("REQUOTE"))
                {
                    HashSet<int> targets = new HashSet<int>();
                    foreach (Issue iss in issues) if (iss.FixCode == "REQUOTE") foreach (int x in iss.AllRecs) targets.Add(x);
                    for (int i = 0; i < Recs.Count; i++) if (Recs[i].Err != 0) targets.Add(i);
                    foreach (int i in targets)
                    {
                        if (i < 0 || i >= Recs.Count) continue;
                        Rec r = Recs[i];
                        if (r.RawStart < 0) continue;
                        Do(new RawOp { R = r, Start = r.RawStart, Src = Source, FocusRec = i, FocusCol = -1 });
                        n++;
                    }
                }
                if (want.Contains("REPLACE_SPECIAL"))
                {
                    string d = S.DelimText;
                    List<Rec> mRecs = new List<Rec>();
                    List<string[]> mAft = new List<string[]>();
                    int firstRec = -1;
                    for (int i = off; i < Recs.Count; i++)
                    {
                        Rec r = Recs[i];
                        string[] a = null;
                        for (int c = 0; c < r.F.Length; c++)
                        {
                            string v = r.F[c];
                            if (!HasSpecial(v)) continue;
                            if (a == null) a = (string[])r.F.Clone();
                            a[c] = v.Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' ').Replace(d, " ");
                        }
                        if (a != null) { if (firstRec < 0) firstRec = i; mRecs.Add(r); mAft.Add(a); n++; }
                    }
                    if (mRecs.Count > 0) ApplyBulkFields(mRecs, mAft, "修正案の適用", firstRec, -1);
                }
                if (want.Contains("TRIM_SPACES"))
                {
                    List<Rec> mRecs = new List<Rec>();
                    List<string[]> mAft = new List<string[]>();
                    int firstRec = -1;
                    for (int i = off; i < Recs.Count; i++)
                    {
                        Rec r = Recs[i];
                        string[] a = null;
                        for (int c = 0; c < r.F.Length; c++)
                        {
                            string v = r.F[c];
                            if (v.Length == 0 || !(IsSpace(v[0]) || IsSpace(v[v.Length - 1]))) continue;
                            if (a == null) a = (string[])r.F.Clone();
                            a[c] = v.Trim(' ', '\t', '　');
                        }
                        if (a != null) { if (firstRec < 0) firstRec = i; mRecs.Add(r); mAft.Add(a); n++; }
                    }
                    if (mRecs.Count > 0) ApplyBulkFields(mRecs, mAft, "修正案の適用", firstRec, -1);
                }
                if (want.Contains("HEADER_STRIP_QUOTES") && off == 1)
                {
                    Rec h = Recs[0];
                    string[] a = (string[])h.F.Clone();
                    for (int c = 0; c < a.Length; c++) a[c] = a[c].Replace("\"", "").Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' ');
                    Do(new FieldsOp { R = h, Before = h.F, After = a, FocusRec = 0, FocusCol = 0 });
                    if (h.RawStart >= 0) Do(new RawOp { R = h, Start = h.RawStart, Src = Source, FocusRec = 0, FocusCol = -1 });
                    n++;
                }
                if (want.Contains("PAD_COLS") && nv > 0)
                {
                    List<Rec> mRecs = new List<Rec>();
                    List<string[]> mAft = new List<string[]>();
                    int firstRec = -1, firstCol = -1;
                    for (int i = off; i < Recs.Count; i++)
                    {
                        Rec r = Recs[i];
                        if (r.F.Length >= nv || IsBlank(r)) continue;
                        string[] a = new string[nv];
                        Array.Copy(r.F, a, r.F.Length);
                        for (int c = r.F.Length; c < nv; c++) a[c] = "";
                        if (firstRec < 0) { firstRec = i; firstCol = r.F.Length; }
                        mRecs.Add(r); mAft.Add(a); n++;
                    }
                    if (mRecs.Count > 0) ApplyBulkFields(mRecs, mAft, "修正案の適用", firstRec, firstCol);
                }
                if (want.Contains("TRIM_EXTRA") && nv > 0)
                {
                    List<Rec> mRecs = new List<Rec>();
                    List<string[]> mAft = new List<string[]>();
                    int firstRec = -1;
                    for (int i = off; i < Recs.Count; i++)
                    {
                        Rec r = Recs[i];
                        if (r.F.Length <= nv) continue;
                        bool empty = true;
                        for (int c = nv; c < r.F.Length; c++) if (r.F[c].Length > 0) { empty = false; break; }
                        if (!empty) continue;
                        string[] a = new string[nv];
                        Array.Copy(r.F, a, nv);
                        if (firstRec < 0) firstRec = i;
                        mRecs.Add(r); mAft.Add(a); n++;
                    }
                    if (mRecs.Count > 0) ApplyBulkFields(mRecs, mAft, "修正案の適用", firstRec, nv - 1);
                }
                List<int> del = new List<int>();
                if (want.Contains("DELETE_FIRST") && Recs.Count > off) del.Add(off);
                bool delBlank = want.Contains("DELETE_BLANK"), delBlank1 = want.Contains("DELETE_BLANK1");
                if (delBlank || delBlank1)
                {
                    bool single = S.Quoted && nv <= 1;
                    for (int i = off; i < Recs.Count; i++)
                    {
                        if (!IsBlank(Recs[i])) continue;
                        if ((single && delBlank1) || (!single && delBlank)) del.Add(i);
                    }
                }
                if (del.Count > 0) { DeleteRecs(del, "行の削除"); n += del.Count; }
            }
            finally { EndBatch(); }
            return n;
        }
    }

    // ------------------------------------------------------------------ データの自動追加・列の一括更新エンジン
    public sealed class FillSpec
    {
        public string Pattern = "seq";       // seq / prefix-seq / random / list / range / fixed
        public long Start = 1;
        public long End = 10;
        public long Step = 1;
        public int PadWidth = 0;
        public string Prefix = "";
        public string Suffix = "";
        public int MinLength = 8;
        public int MaxLength = 8;
        public string Charset = "alnum";     // alnum / lower-num / upper-num / alpha / lower / upper / digits / hex-lower / hex-upper / uuid / custom
        public string CustomChars = "";
        public bool Unique = false;
        public string Seed = "";
        public string[] Items = new string[0];
        public int RepeatEach = 1;
        public string Order = "cycle";       // cycle / bounce / random
        public string FixedValue = "";
    }
    public sealed class FillResult
    {
        public int Added;
        public int Updated;
        public int Skipped;
        public int Unchanged;
        public int FirstRec = -1;
        public int LastRec = -1;
    }
    public static class DataGenerator
    {
        public const int MaxCount = 1000000;
        public const int MaxRandomLength = 10000;
        public const int MaxPadWidth = 32;

        public static string CharsetChars(string charset, string customChars)
        {
            string cs = (charset ?? "alnum").Trim().ToLowerInvariant();
            switch (cs)
            {
                case "alnum": return "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz";
                case "lower-num": return "0123456789abcdefghijklmnopqrstuvwxyz";
                case "upper-num": return "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ";
                case "alpha": return "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz";
                case "lower": return "abcdefghijklmnopqrstuvwxyz";
                case "upper": return "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
                case "digits": return "0123456789";
                case "hex-lower": return "0123456789abcdef";
                case "hex-upper": return "0123456789ABCDEF";
                case "custom": return customChars ?? "";
            }
            return null;
        }
        public static string CharsetLabel(string charset)
        {
            string cs = (charset ?? "alnum").Trim().ToLowerInvariant();
            switch (cs)
            {
                case "alnum": return "英数字";
                case "lower-num": return "英小文字+数字";
                case "upper-num": return "英大文字+数字";
                case "alpha": return "英字のみ";
                case "lower": return "英小文字のみ";
                case "upper": return "英大文字のみ";
                case "digits": return "数字のみ";
                case "hex-lower": return "16進数(小文字)";
                case "hex-upper": return "16進数(大文字)";
                case "uuid": return "UUID";
                case "custom": return "カスタム";
            }
            return charset ?? "";
        }
        static string DistinctChars(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            StringBuilder sb = new StringBuilder(s.Length);
            HashSet<char> seen = new HashSet<char>();
            for (int i = 0; i < s.Length; i++) if (seen.Add(s[i])) sb.Append(s[i]);
            return sb.ToString();
        }
        static long EstimateCapacity(int distinctChars, int minLen, int maxLen, long capLimit)
        {
            if (distinctChars <= 0 || minLen < 1 || maxLen < minLen) return 0;
            if (distinctChars == 1) return Math.Min(capLimit, (long)(maxLen - minLen + 1));
            long total = 0;
            long cur = 1;
            for (int len = 1; len <= maxLen; len++)
            {
                if (cur > capLimit / distinctChars) cur = capLimit;
                else cur *= distinctChars;
                if (len >= minLen)
                {
                    if (total >= capLimit - cur) return capLimit;
                    total += cur;
                }
            }
            return total;
        }
        public static string FormatNumber(long value, int padWidth)
        {
            if (padWidth <= 0) return value.ToString(CultureInfo.InvariantCulture);
            return value.ToString("D" + padWidth, CultureInfo.InvariantCulture);
        }
        static Random CreateRng(string seed, out bool seeded)
        {
            if (!string.IsNullOrWhiteSpace(seed))
            {
                seeded = true;
                int iv;
                if (int.TryParse(seed.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out iv)) return new Random(iv);
                // 再現性のある FNV-1a 32bit ハッシュ
                unchecked
                {
                    uint h = 2166136261U;
                    string s = seed.Trim();
                    for (int i = 0; i < s.Length; i++)
                    {
                        h ^= (uint)s[i];
                        h *= 16777619U;
                    }
                    return new Random((int)h);
                }
            }
            seeded = false;
            byte[] b = new byte[4];
            using (RNGCryptoServiceProvider cr = new RNGCryptoServiceProvider()) { cr.GetBytes(b); }
            return new Random(BitConverter.ToInt32(b, 0));
        }
        static ulong NextULong(Random rng, ulong exclusiveMax)
        {
            if (exclusiveMax <= 1UL) return 0UL;
            if (exclusiveMax <= (ulong)int.MaxValue) return (ulong)rng.Next((int)exclusiveMax);
            ulong rem = (ulong.MaxValue - exclusiveMax + 1UL) % exclusiveMax;
            ulong limit = ulong.MaxValue - rem;
            byte[] buf = new byte[8];
            while (true)
            {
                rng.NextBytes(buf);
                ulong v = BitConverter.ToUInt64(buf, 0);
                if (v <= limit) return v % exclusiveMax;
            }
        }
        static string GenerateUuid(Random rng, bool seeded)
        {
            if (!seeded) return Guid.NewGuid().ToString("D");
            byte[] b = new byte[16];
            rng.NextBytes(b);
            b[6] = (byte)((b[6] & 0x0F) | 0x40);
            b[8] = (byte)((b[8] & 0x3F) | 0x80);
            char[] hex = new char[36];
            const string hx = "0123456789abcdef";
            int p = 0;
            for (int i = 0; i < 16; i++)
            {
                if (i == 4 || i == 6 || i == 8 || i == 10) hex[p++] = '-';
                hex[p++] = hx[b[i] >> 4];
                hex[p++] = hx[b[i] & 0x0F];
            }
            return new string(hex);
        }
        static ulong RangeSpan(long start, long end, long step, out ulong stepMag, out bool ascending)
        {
            ascending = start <= end;
            ulong diff = ascending ? unchecked((ulong)end - (ulong)start) : unchecked((ulong)start - (ulong)end);
            stepMag = step < 0 ? unchecked((ulong)(-(step + 1L)) + 1UL) : (ulong)step;
            if (stepMag == 0UL) return 0UL;
            if (diff == ulong.MaxValue && stepMag == 1UL) return ulong.MaxValue;
            return (diff / stepMag) + 1UL;
        }
        static long RangeValueAt(long start, ulong stepMag, bool ascending, ulong offset)
        {
            ulong delta = unchecked(offset * stepMag);
            return ascending ? unchecked((long)((ulong)start + delta)) : unchecked((long)((ulong)start - delta));
        }

        public static string Validate(FillSpec spec, int count)
        {
            if (spec == null) return "生成設定が指定されていません。";
            if (count <= 0) return "対象の行数が 0 件です。";
            if (count > MaxCount) return "一度に処理できる上限（" + MaxCount.ToString("N0") + " 行）を超えています。";
            if (spec.RepeatEach < 1) return "各値の連続回数には 1 以上を指定してください。";
            string pat = (spec.Pattern ?? "").Trim().ToLowerInvariant();
            if (pat == "seq" || pat == "prefix-seq")
            {
                if (spec.Step == 0) return "増分（ステップ）には 0 以外を指定してください。";
                if (spec.PadWidth < 0 || spec.PadWidth > MaxPadWidth) return "ゼロ埋め桁数は 0 ～ " + MaxPadWidth + " で指定してください。";
                long maxSlot = (long)(count - 1) / spec.RepeatEach;
                try
                {
                    decimal lastVal = (decimal)spec.Start + (decimal)maxSlot * (decimal)spec.Step;
                    if (lastVal > long.MaxValue || lastVal < long.MinValue)
                        return "連番の値が数値の上限を超えます。開始値・増分・行数を見直してください。";
                }
                catch (OverflowException)
                {
                    return "連番の値が数値の上限を超えます。開始値・増分・行数を見直してください。";
                }
                return null;
            }
            if (pat == "random")
            {
                string cs = (spec.Charset ?? "alnum").Trim().ToLowerInvariant();
                if (cs == "uuid") return null;
                string chars = CharsetChars(cs, spec.CustomChars);
                if (chars == null) return "文字種の指定が正しくありません（" + spec.Charset + "）。";
                if (chars.Length == 0) return "カスタム文字種に 1 文字以上を指定してください。";
                if (spec.MinLength < 1 || spec.MinLength > MaxRandomLength)
                    return "文字数（最小）は 1 ～ " + MaxRandomLength.ToString("N0") + " で指定してください。";
                if (spec.MaxLength < spec.MinLength || spec.MaxLength > MaxRandomLength)
                    return "文字数（最大）は最小文字数以上・" + MaxRandomLength.ToString("N0") + " 以下で指定してください。";
                if (spec.Unique)
                {
                    string distinct = DistinctChars(chars);
                    long cap = EstimateCapacity(distinct.Length, spec.MinLength, spec.MaxLength, (long)count + 1L);
                    if (cap < count)
                        return "指定した文字種・文字数では重複なしで " + count.ToString("N0") + " 件を生成できません（最大 " + cap.ToString("N0") + " 通り）。文字数を増やすか「重複しない」を外してください。";
                }
                return null;
            }
            if (pat == "list")
            {
                if (spec.Items == null || spec.Items.Length == 0) return "繰り返す候補文字列を 1 つ以上入力してください。";
                string ord = (spec.Order ?? "cycle").Trim().ToLowerInvariant();
                if (ord != "cycle" && ord != "bounce" && ord != "random") return "繰り返し順の指定が正しくありません（cycle / bounce / random）。";
                return null;
            }
            if (pat == "range")
            {
                if (spec.Step == 0) return "ステップ（間隔）には 1 以上を指定してください。";
                if (spec.PadWidth < 0 || spec.PadWidth > MaxPadWidth) return "ゼロ埋め桁数は 0 ～ " + MaxPadWidth + " で指定してください。";
                string ord = (spec.Order ?? "cycle").Trim().ToLowerInvariant();
                if (ord != "cycle" && ord != "bounce" && ord != "random") return "繰り返し順の指定が正しくありません（cycle / bounce / random）。";
                return null;
            }
            if (pat == "fixed") return null;
            return "生成パターンの指定が正しくありません（" + spec.Pattern + "）。";
        }

        public static string DeterministicAt(FillSpec spec, int index)
        {
            string pat = (spec.Pattern ?? "").Trim().ToLowerInvariant();
            int rep = Math.Max(1, spec.RepeatEach);
            long slot = (long)index / rep;
            if (pat == "seq")
            {
                long v = spec.Start + slot * spec.Step;
                return FormatNumber(v, spec.PadWidth);
            }
            if (pat == "prefix-seq")
            {
                long v = spec.Start + slot * spec.Step;
                return (spec.Prefix ?? "") + FormatNumber(v, spec.PadWidth) + (spec.Suffix ?? "");
            }
            if (pat == "list")
            {
                int m = spec.Items.Length;
                string ord = (spec.Order ?? "cycle").Trim().ToLowerInvariant();
                int k;
                if (ord == "bounce" && m > 1)
                {
                    long period = 2L * (m - 1);
                    int p = (int)(slot % period);
                    k = p < m ? p : (int)(period - p);
                }
                else k = (int)(slot % m);
                return spec.Items[k] ?? "";
            }
            if (pat == "range")
            {
                ulong stepMag; bool asc;
                ulong span = RangeSpan(spec.Start, spec.End, spec.Step, out stepMag, out asc);
                string ord = (spec.Order ?? "cycle").Trim().ToLowerInvariant();
                ulong offset;
                if (ord == "bounce" && span > 1UL && span <= (ulong.MaxValue / 2UL))
                {
                    ulong period = 2UL * (span - 1UL);
                    ulong p = ((ulong)slot) % period;
                    offset = p < span ? p : (period - p);
                }
                else offset = ((ulong)slot) % span;
                long v = RangeValueAt(spec.Start, stepMag, asc, offset);
                return (spec.Prefix ?? "") + FormatNumber(v, spec.PadWidth) + (spec.Suffix ?? "");
            }
            if (pat == "fixed") return spec.FixedValue ?? "";
            return "";
        }

        public static bool IsRandomPattern(FillSpec spec)
        {
            if (spec == null) return false;
            string pat = (spec.Pattern ?? "").Trim().ToLowerInvariant();
            if (pat == "random") return true;
            if (pat == "list" || pat == "range")
                return string.Equals((spec.Order ?? "cycle").Trim(), "random", StringComparison.OrdinalIgnoreCase);
            return false;
        }

        public static string[] PreviewIndices(FillSpec spec, int totalCount, int[] indices)
        {
            string err = Validate(spec, totalCount);
            if (err != null) throw new ArgumentException(err);
            if (indices == null || indices.Length == 0) return new string[0];
            if (!IsRandomPattern(spec))
            {
                string[] res = new string[indices.Length];
                for (int i = 0; i < indices.Length; i++) res[i] = DeterministicAt(spec, indices[i]);
                return res;
            }
            if (!string.IsNullOrWhiteSpace(spec.Seed) && totalCount <= 2000)
            {
                string[] all = Generate(spec, totalCount);
                string[] res = new string[indices.Length];
                for (int i = 0; i < indices.Length; i++) res[i] = (indices[i] >= 0 && indices[i] < all.Length) ? all[indices[i]] : "";
                return res;
            }
            return Generate(spec, indices.Length);
        }

        public static string[] Generate(FillSpec spec, int count)
        {
            string err = Validate(spec, count);
            if (err != null) throw new ArgumentException(err);
            string pat = (spec.Pattern ?? "").Trim().ToLowerInvariant();
            if (!IsRandomPattern(spec))
            {
                string[] res = new string[count];
                for (int i = 0; i < count; i++) res[i] = DeterministicAt(spec, i);
                return res;
            }
            bool seeded;
            Random rng = CreateRng(spec.Seed, out seeded);
            int rep = Math.Max(1, spec.RepeatEach);
            if (pat == "list")
            {
                string[] res = new string[count];
                int m = spec.Items.Length;
                string cur = "";
                for (int i = 0; i < count; i++)
                {
                    if (i % rep == 0) cur = spec.Items[rng.Next(m)] ?? "";
                    res[i] = cur;
                }
                return res;
            }
            if (pat == "range")
            {
                ulong stepMag; bool asc;
                ulong span = RangeSpan(spec.Start, spec.End, spec.Step, out stepMag, out asc);
                string pre = spec.Prefix ?? "", suf = spec.Suffix ?? "";
                string[] res = new string[count];
                string cur = "";
                for (int i = 0; i < count; i++)
                {
                    if (i % rep == 0)
                    {
                        ulong off = NextULong(rng, span);
                        long v = RangeValueAt(spec.Start, stepMag, asc, off);
                        cur = pre + FormatNumber(v, spec.PadWidth) + suf;
                    }
                    res[i] = cur;
                }
                return res;
            }
            return GenerateRandom(spec, count, rng, seeded);
        }

        static string[] GenerateRandom(FillSpec spec, int count, Random rng, bool seeded)
        {
            string cs = (spec.Charset ?? "alnum").Trim().ToLowerInvariant();
            string pre = spec.Prefix ?? "", suf = spec.Suffix ?? "";
            string[] res = new string[count];
            if (cs == "uuid")
            {
                if (!spec.Unique)
                {
                    for (int i = 0; i < count; i++) res[i] = pre + GenerateUuid(rng, seeded) + suf;
                    return res;
                }
                HashSet<string> usedU = new HashSet<string>();
                for (int i = 0; i < count; i++)
                {
                    string v;
                    do { v = pre + GenerateUuid(rng, seeded) + suf; } while (!usedU.Add(v));
                    res[i] = v;
                }
                return res;
            }
            string chars = CharsetChars(cs, spec.CustomChars);
            int minLen = spec.MinLength, maxLen = spec.MaxLength;
            if (!spec.Unique)
            {
                char[] buf = new char[maxLen];
                int clen = chars.Length;
                for (int i = 0; i < count; i++)
                {
                    int len = minLen == maxLen ? minLen : rng.Next(minLen, maxLen + 1);
                    for (int k = 0; k < len; k++) buf[k] = chars[rng.Next(clen)];
                    res[i] = pre + new string(buf, 0, len) + suf;
                }
                return res;
            }
            // ユニーク保証
            string distinct = DistinctChars(chars);
            int dlen = distinct.Length;
            long fyLimit = Math.Min(2000000L, Math.Max(200000L, (long)count * 2L));
            long cap = EstimateCapacity(dlen, minLen, maxLen, fyLimit + 1L);
            if (cap <= fyLimit && (long)count * 2L > cap)
            {
                // 小さな空間で高密度なユニーク生成: 衝突ゼロの部分 Fisher-Yates
                int total = (int)cap;
                long[] buckets = new long[maxLen - minLen + 1];
                for (int k = 0; k < buckets.Length; k++)
                {
                    int len = minLen + k;
                    long b = 1;
                    for (int p = 0; p < len; p++) b *= dlen;
                    buckets[k] = b;
                }
                int[] perm = new int[total];
                for (int i = 0; i < total; i++) perm[i] = i;
                char[] buf = new char[maxLen];
                for (int i = 0; i < count; i++)
                {
                    int j = i + rng.Next(total - i);
                    int x = perm[j];
                    perm[j] = perm[i];
                    int bi = 0;
                    long rem = x;
                    while (bi < buckets.Length - 1 && rem >= buckets[bi]) { rem -= buckets[bi]; bi++; }
                    int len = minLen + bi;
                    if (dlen == 1) { for (int k = 0; k < len; k++) buf[k] = distinct[0]; }
                    else
                    {
                        for (int k = len - 1; k >= 0; k--) { buf[k] = distinct[(int)(rem % dlen)]; rem /= dlen; }
                    }
                    res[i] = pre + new string(buf, 0, len) + suf;
                }
                return res;
            }
            // 大空間: 重み付き長さ選択 + HashSet による高速重複排除
            long[] weights = new long[maxLen - minLen + 1];
            long weightSum = 0;
            for (int k = 0; k < weights.Length; k++)
            {
                long w = EstimateCapacity(dlen, minLen + k, minLen + k, 1000000000L);
                weights[k] = w;
                weightSum += w;
            }
            HashSet<string> used = new HashSet<string>();
            char[] rbuf = new char[maxLen];
            for (int i = 0; i < count; i++)
            {
                while (true)
                {
                    int len = minLen;
                    if (minLen < maxLen)
                    {
                        long pick = (long)NextULong(rng, (ulong)weightSum);
                        long acc = 0;
                        for (int k = 0; k < weights.Length; k++)
                        {
                            acc += weights[k];
                            if (pick < acc) { len = minLen + k; break; }
                        }
                    }
                    for (int k = 0; k < len; k++) rbuf[k] = distinct[rng.Next(dlen)];
                    string v = pre + new string(rbuf, 0, len) + suf;
                    if (used.Add(v)) { res[i] = v; break; }
                }
            }
            return res;
        }

        public static string Describe(FillSpec spec)
        {
            if (spec == null) return "";
            string pat = (spec.Pattern ?? "").Trim().ToLowerInvariant();
            switch (pat)
            {
                case "seq":
                    return "連番: " + FormatNumber(spec.Start, spec.PadWidth) + "～（" + (spec.Step >= 0 ? "+" : "") + spec.Step + "）";
                case "prefix-seq":
                    return "固定文字列+連番: " + (spec.Prefix ?? "") + FormatNumber(spec.Start, spec.PadWidth) + (spec.Suffix ?? "") + "～";
                case "random":
                    if (string.Equals((spec.Charset ?? "").Trim(), "uuid", StringComparison.OrdinalIgnoreCase)) return "ランダム文字列: UUID";
                    string lenStr = spec.MinLength == spec.MaxLength ? (spec.MinLength + "文字") : (spec.MinLength + "～" + spec.MaxLength + "文字");
                    return "ランダム文字列: " + CharsetLabel(spec.Charset) + "・" + lenStr;
                case "list":
                    int n = spec.Items == null ? 0 : spec.Items.Length;
                    return "複数文字列の繰り返し: " + n + " 候補";
                case "range":
                    return "範囲数値の繰り返し: " + FormatNumber(spec.Start, spec.PadWidth) + "～" + FormatNumber(spec.End, spec.PadWidth);
                case "fixed":
                    string fv = spec.FixedValue ?? "";
                    if (fv.Length == 0) return "固定文字列: （空白）";
                    return "固定文字列: " + (fv.Length > 16 ? fv.Substring(0, 16) + "…" : fv);
            }
            return pat;
        }

        public static string CheckForDoc(CsvDoc doc, string[] sampleValues)
        {
            if (doc == null || doc.S.Quoted || sampleValues == null) return null;
            for (int i = 0; i < sampleValues.Length; i++)
            {
                string v = sampleValues[i];
                if (v != null && doc.HasSpecial(v))
                    return "注意: 現在の読み込み設定は「引用符を解釈しない」のため、区切り文字（" + ReadSettings.DelimName(doc.S.Delimiter) + "）や改行を含む値は JMeter で列・行ずれの原因になります。";
            }
            return null;
        }
    }

    // ------------------------------------------------------------------ 文字コード・解析
    public sealed class DecodedText
    {
        public string Text; public string EncKey; public string Warning;
    }
    public static class Codec
    {
        public static readonly string[] SaveKeys = { "UTF-8", "UTF-8-BOM", "Shift_JIS", "EUC-JP", "UTF-16LE", "UTF-16BE" };
        public static string EncLabel(string key)
        {
            switch (key)
            {
                case "UTF-8": return "UTF-8";
                case "UTF-8-BOM": return "UTF-8（BOM 付き）";
                case "Shift_JIS": return "Shift_JIS（CP932）";
                case "EUC-JP": return "EUC-JP";
                case "UTF-16LE": return "UTF-16 LE（BOM 付き）";
                case "UTF-16BE": return "UTF-16 BE（BOM 付き）";
            }
            return key;
        }
        static Encoding Get(int cp, EncoderFallback ef, DecoderFallback df) { return Encoding.GetEncoding(cp, ef, df); }
        public static Encoding ForKey(string key, EncoderFallback ef)
        {
            DecoderFallback df = DecoderFallback.ExceptionFallback;
            switch (key)
            {
                case "UTF-8": case "UTF-8-BOM": return Get(65001, ef, df);
                case "Shift_JIS": return Get(932, ef, df);
                case "EUC-JP": return Get(51932, ef, df);
                case "UTF-16LE": return Get(1200, ef, df);
                case "UTF-16BE": return Get(1201, ef, df);
            }
            throw new ArgumentException("文字コード: " + key);
        }
        public static byte[] Preamble(string key)
        {
            if (key == "UTF-8-BOM") return new byte[] { 0xEF, 0xBB, 0xBF };
            if (key == "UTF-16LE") return new byte[] { 0xFF, 0xFE };
            if (key == "UTF-16BE") return new byte[] { 0xFE, 0xFF };
            return new byte[0];
        }

        sealed class RecordingFallback : EncoderFallback
        {
            public List<int> Pos; public int Count; public bool Record = true;
            public override EncoderFallbackBuffer CreateFallbackBuffer() { return new Buf(this); }
            public override int MaxCharCount { get { return 1; } }
            sealed class Buf : EncoderFallbackBuffer
            {
                readonly RecordingFallback o; int left;
                public Buf(RecordingFallback o) { this.o = o; }
                void Note(int index) { if (!o.Record) return; o.Count++; if (o.Pos.Count < 1000) o.Pos.Add(index); }
                public override bool Fallback(char c, int index) { Note(index); left = 1; return true; }
                public override bool Fallback(char hi, char lo, int index) { Note(index); left = 1; return true; }
                public override char GetNextChar() { if (left > 0) { left--; return '?'; } return '\0'; }
                public override bool MovePrevious() { if (left == 0) { left = 1; return true; } return false; }
                public override int Remaining { get { return left; } }
                public override void Reset() { left = 0; }
            }
        }
        // 文字列 → バイト列。表せない文字は ? にして、位置を bad に入れる
        public static byte[] Encode(string text, string key, List<int> bad, out int badCount)
        {
            RecordingFallback fb = new RecordingFallback { Pos = bad };
            Encoding enc = ForKey(key, fb);
            int n = enc.GetByteCount(text);
            fb.Record = false;
            byte[] pre = Preamble(key);
            byte[] b = new byte[pre.Length + n];
            Array.Copy(pre, b, pre.Length);
            enc.GetBytes(text, 0, text.Length, b, pre.Length);
            badCount = fb.Count;
            return b;
        }
        // チェック専用: バイト列を確保せず、表せない文字の位置と件数だけを求める
        public static void CheckEncodable(string text, string key, List<int> bad, out int badCount)
        {
            RecordingFallback fb = new RecordingFallback { Pos = bad };
            Encoding enc = ForKey(key, fb);
            enc.GetByteCount(text);
            badCount = fb.Count;
        }

        // ファイルのバイト列 → 文字列（BOM・UTF-8・Shift_JIS を自動で判別）
        public static DecodedText Decode(byte[] b, string jmeterEncoding)
        {
            DecodedText d = new DecodedText();
            int n = b.Length;
            if (n >= 4 && b[0] == 0x50 && b[1] == 0x4B && b[2] == 0x03 && b[3] == 0x04)
                throw new InvalidDataException("Excel ブック（.xlsx）などの ZIP 形式のファイルです。Excel で「CSV UTF-8（コンマ区切り）」または「テキスト（タブ区切り）」として保存してから開いてください。");
            if (n >= 8 && b[0] == 0xD0 && b[1] == 0xCF && b[2] == 0x11 && b[3] == 0xE0)
                throw new InvalidDataException("Excel 97-2003 ブック（.xls）などのファイルです。CSV として保存してから開いてください。");
            if (n >= 3 && b[0] == 0xEF && b[1] == 0xBB && b[2] == 0xBF)
            {
                d.EncKey = "UTF-8-BOM";
                try { d.Text = new UTF8Encoding(false, true).GetString(b, 3, n - 3); }
                catch (DecoderFallbackException) { d.Text = new UTF8Encoding(false, false).GetString(b, 3, n - 3); d.Warning = "UTF-8 として読めない部分があります（� で表示しています）"; }
                return d;
            }
            if (n >= 2 && b[0] == 0xFF && b[1] == 0xFE) { d.EncKey = "UTF-16LE"; d.Text = Encoding.Unicode.GetString(b, 2, n - 2); return d; }
            if (n >= 2 && b[0] == 0xFE && b[1] == 0xFF) { d.EncKey = "UTF-16BE"; d.Text = Encoding.BigEndianUnicode.GetString(b, 2, n - 2); return d; }
            if (Array.IndexOf(b, (byte)0) >= 0)
            {
                string u16Key = SaveKeyForJava(jmeterEncoding);
                if ((u16Key == "UTF-16LE" || u16Key == "UTF-16BE") && (n % 2 == 0))
                {
                    Encoding u16 = u16Key == "UTF-16LE" ? Encoding.Unicode : Encoding.BigEndianUnicode;
                    d.EncKey = u16Key;
                    d.Text = u16.GetString(b);
                    return d;
                }
                throw new InvalidDataException("テキストファイルではありません（NUL 文字を含みます）。CSV / TSV のテキストファイルを開いてください。");
            }
            try { d.Text = new UTF8Encoding(false, true).GetString(b); d.EncKey = "UTF-8"; return d; }
            catch (DecoderFallbackException) { }
            string pref = SaveKeyForJava(jmeterEncoding);
            if (pref == "EUC-JP")
            {
                try { d.Text = Get(51932, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback).GetString(b); d.EncKey = "EUC-JP"; return d; }
                catch (DecoderFallbackException) { }
            }
            try { d.Text = Get(932, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback).GetString(b); d.EncKey = "Shift_JIS"; return d; }
            catch (DecoderFallbackException) { }
            d.Text = new UTF8Encoding(false, false).GetString(b);
            d.EncKey = "UTF-8";
            d.Warning = "文字コードを判別できません（UTF-8 / Shift_JIS のどちらとしても読めない部分を � で表示しています）。このまま保存すると、その部分が � に置き換わります";
            return d;
        }

        // JMeter（Java）の文字コード名 → .NET の Encoding（判別できない場合は null）
        public static Encoding JavaCharset(string name)
        {
            string u = (name ?? "").Trim().ToUpperInvariant().Replace('_', '-');
            EncoderFallback ef = EncoderFallback.ExceptionFallback;
            DecoderFallback df = DecoderFallback.ExceptionFallback;
            switch (u)
            {
                case "UTF-8": case "UTF8": return Get(65001, ef, df);
                case "SHIFT-JIS": case "SJIS": case "MS932": case "WINDOWS-31J": case "CP932": case "CSWINDOWS31J": case "X-SJIS": case "MS-KANJI": return Get(932, ef, df);
                case "EUC-JP": case "EUCJP": case "EUCJIS": return Get(51932, ef, df);
                case "ISO-8859-1": case "ISO8859-1": case "LATIN1": case "ISO-LATIN-1": return Get(28591, ef, df);
                case "US-ASCII": case "ASCII": return Get(20127, ef, df);
                case "UTF-16LE": case "UNICODELITTLEUNMARKED": return Get(1200, ef, df);
                case "UTF-16BE": case "UNICODEBIGUNMARKED": return Get(1201, ef, df);
                case "UTF-16": case "UTF16": return Get(1201, ef, df);
                case "WINDOWS-1252": case "CP1252": return Get(1252, ef, df);
            }
            try { return Encoding.GetEncoding((name ?? "").Trim(), ef, df); } catch (ArgumentException) { return null; }
        }
        public static bool IsJavaShiftJis(string name)
        {
            string u = (name ?? "").Trim().ToUpperInvariant().Replace('_', '-');
            return u == "SHIFT-JIS" || u == "SJIS" || u == "X-SJIS";
        }
        // JMeter の文字コード名 → 保存の文字コード（保存できない名前は null）
        public static string SaveKeyForJava(string name)
        {
            string u = (name ?? "").Trim().ToUpperInvariant().Replace('_', '-');
            switch (u)
            {
                case "UTF-8": case "UTF8": return "UTF-8";
                case "SHIFT-JIS": case "SJIS": case "MS932": case "WINDOWS-31J": case "CP932": case "CSWINDOWS31J": case "X-SJIS": case "MS-KANJI": return "Shift_JIS";
                case "EUC-JP": case "EUCJP": case "EUCJIS": return "EUC-JP";
                case "UTF-16LE": return "UTF-16LE";
                case "UTF-16BE": case "UTF-16": return "UTF-16BE";
            }
            return null;
        }

        sealed class StrPool
        {
            const int Mask = 8191;
            readonly string[] slots = new string[Mask + 1];
            public string Get(string src, int start, int len)
            {
                if (len <= 0) return "";
                if (len > 64) return src.Substring(start, len);
                unchecked
                {
                    uint h = 2166136261U;
                    int end = start + len;
                    for (int p = start; p < end; p++) { h ^= src[p]; h *= 16777619U; }
                    int idx = (int)(h & Mask);
                    string s = slots[idx];
                    if (s != null && s.Length == len && string.CompareOrdinal(src, start, s, 0, len) == 0) return s;
                    s = src.Substring(start, len);
                    slots[idx] = s;
                    return s;
                }
            }
            public string Get(StringBuilder sb)
            {
                int len = sb.Length;
                if (len <= 0) return "";
                if (len > 64) return sb.ToString();
                unchecked
                {
                    uint h = 2166136261U;
                    for (int p = 0; p < len; p++) { h ^= sb[p]; h *= 16777619U; }
                    int idx = (int)(h & Mask);
                    string s = slots[idx];
                    if (s != null && s.Length == len)
                    {
                        bool eq = true;
                        for (int p = 0; p < len; p++) if (s[p] != sb[p]) { eq = false; break; }
                        if (eq) return s;
                    }
                    s = sb.ToString();
                    slots[idx] = s;
                    return s;
                }
            }
        }

        // 引用符を解釈する読み方（JMeter の csvReadFile と同じ。ただし誤りがあっても止めずに読み、その件に印を付ける）
        public static void ParseQuoted(string t, char dc, List<Rec> recs, Action<int> progress, int[] terms, ref int quotedFields, ref int fields)
        {
            ParseQuoted(t, dc, recs, progress, terms, ref quotedFields, ref fields, null);
        }
        public static void ParseQuoted(string t, char dc, List<Rec> recs, Action<int> progress, int[] terms, ref int quotedFields, ref int fields, Func<bool> isCancelled)
        {
            int i = 0, n = t.Length, line = 1, nextReport = 1 << 18;
            List<string> list = new List<string>(16);
            StringBuilder sb = new StringBuilder(128);
            StrPool pool = new StrPool();
            bool sized = false;
            while (i < n)
            {
                if (i >= nextReport)
                {
                    if (isCancelled != null && isCancelled()) return;
                    if (progress != null) progress((int)(i * 100L / n));
                    nextReport = i + (1 << 18);
                }
                if (!sized && recs.Count == 64 && i > 0)
                {
                    long est = (long)n * 64L / i + 64L;
                    if (est > recs.Capacity && est <= 5000000L) recs.Capacity = (int)est;
                    sized = true;
                }
                int start = i, recLine = line, state = 0, contentEnd = n;
                int fStart = i, fLen = 0;
                byte err = 0, term = 0;
                bool push = false, eol = false, useSb = false, multiline = false;
                bool count = recs.Count < 2000;
                list.Clear(); sb.Length = 0;
                while (i < n)
                {
                    char ch = t[i++];
                    push = false;
                    switch (state)
                    {
                        case 0:
                            if (ch == '"') { state = 2; fStart = i; useSb = false; if (count) quotedFields++; }
                            else if (ch == dc || ch == '\n' || ch == '\r') { push = true; fStart = i - 1; fLen = 0; useSb = false; }
                            else { state = 1; fStart = i - 1; useSb = false; }
                            break;
                        case 1:
                            if (ch == '"')
                            {
                                if (!useSb) { sb.Length = 0; sb.Append(t, fStart, (i - 1) - fStart); useSb = true; }
                                sb.Append('"');
                                if (err == 0) err = 1;
                            }
                            else if (ch == dc || ch == '\n' || ch == '\r') { push = true; state = 0; if (!useSb) fLen = (i - 1) - fStart; }
                            else if (useSb) sb.Append(ch);
                            break;
                        case 2:
                            if (ch == '"') { state = 3; if (!useSb) fLen = (i - 1) - fStart; }
                            else
                            {
                                if (ch == '\n' || (ch == '\r' && (i >= n || t[i] != '\n'))) { multiline = true; line++; }
                                if (useSb) sb.Append(ch);
                            }
                            break;
                        default:
                            if (ch == '"')
                            {
                                if (!useSb) { sb.Length = 0; sb.Append(t, fStart, fLen); useSb = true; }
                                sb.Append('"');
                                state = 2;
                            }
                            else if (ch == dc || ch == '\n' || ch == '\r') { push = true; state = 0; }
                            else
                            {
                                if (!useSb) { sb.Length = 0; sb.Append(t, fStart, fLen); useSb = true; }
                                sb.Append(ch);
                                state = 1;
                                if (err == 0) err = 1;
                            }
                            break;
                    }
                    if (push)
                    {
                        list.Add(useSb ? pool.Get(sb) : pool.Get(t, fStart, fLen));
                        sb.Length = 0; useSb = false; fLen = 0; fStart = i;
                        if (count) fields++;
                        if (ch == '\n' || ch == '\r')
                        {
                            contentEnd = i - 1;
                            if (ch == '\r' && i < n && t[i] == '\n') { i++; term = 2; }
                            else term = (byte)(ch == '\n' ? 1 : 3);
                            line++;
                            eol = true;
                            break;
                        }
                    }
                }
                if (!eol)
                {
                    contentEnd = n;
                    if (state == 2)
                    {
                        // 閉じていない引用符: JMeter はファイルの最後までを 1 つの値として読む。表示では、この行（最初の改行まで）だけを 1 件にする
                        int j = start;
                        while (j < n && t[j] != '\n' && t[j] != '\r') j++;
                        contentEnd = j;
                        list.Clear();
                        int k = 0;
                        string line1 = t.Substring(start, j - start);
                        LenientLine(line1, ref k, dc, list);
                        if (j < n)
                        {
                            if (t[j] == '\r' && j + 1 < n && t[j + 1] == '\n') { i = j + 2; term = 2; }
                            else { i = j + 1; term = (byte)(t[j] == '\n' ? 1 : 3); }
                        }
                        else { i = n; term = 0; }
                        multiline = false;
                        line = recLine + (term != 0 ? 1 : 0);
                        err = 2;
                    }
                    else if (state == 1) { list.Add(useSb ? pool.Get(sb) : pool.Get(t, fStart, n - fStart)); if (count) fields++; }
                    else if (state == 3) { list.Add(useSb ? pool.Get(sb) : pool.Get(t, fStart, fLen)); if (count) fields++; }
                    else if (push) { list.Add(""); if (count) fields++; }
                }
                terms[term]++;
                Rec r = new Rec(list.ToArray());
                r.RawStart = start; r.RawLen = contentEnd - start; r.Term = term; r.Line = recLine; r.Err = err; r.Flags = (byte)(multiline ? 1 : 0);
                recs.Add(r);
            }
            if (progress != null) progress(100);
        }
        static void LenientLine(string s, ref int i, char dc, List<string> list)
        {
            StringBuilder sb = new StringBuilder();
            int state = 0;
            while (i < s.Length)
            {
                char ch = s[i++];
                if (state == 2) { if (ch == '"') state = 3; else sb.Append(ch); continue; }
                if (state == 3) { if (ch == '"') { sb.Append('"'); state = 2; continue; } if (ch == dc) { list.Add(sb.ToString()); sb.Length = 0; state = 0; continue; } sb.Append(ch); state = 1; continue; }
                if (ch == dc) { list.Add(sb.ToString()); sb.Length = 0; state = 0; continue; }
                if (ch == '"' && state == 0) { state = 2; continue; }
                sb.Append(ch); state = 1;
            }
            list.Add(sb.ToString());
        }
        // 引用符を解釈しない読み方（JMeter の readLine + JOrphanUtils.split と同じ）
        public static void ParsePlain(string t, string delim, List<Rec> recs, Action<int> progress, int[] terms)
        {
            ParsePlain(t, delim, recs, progress, terms, null);
        }
        public static void ParsePlain(string t, string delim, List<Rec> recs, Action<int> progress, int[] terms, Func<bool> isCancelled)
        {
            int i = 0, n = t.Length, line = 1, nextReport = 1 << 18;
            int sl = string.IsNullOrEmpty(delim) ? 0 : delim.Length;
            char dc = sl == 1 ? delim[0] : '\0';
            List<string> list = new List<string>(16);
            StrPool pool = new StrPool();
            bool sized = false;
            string[] emptyArr = new string[0];
            while (i < n)
            {
                if (i >= nextReport)
                {
                    if (isCancelled != null && isCancelled()) return;
                    if (progress != null) progress((int)(i * 100L / n));
                    nextReport = i + (1 << 18);
                }
                if (!sized && recs.Count == 64 && i > 0)
                {
                    long est = (long)n * 64L / i + 64L;
                    if (est > recs.Capacity && est <= 5000000L) recs.Capacity = (int)est;
                    sized = true;
                }
                int start = i, j = i;
                while (j < n && t[j] != '\n' && t[j] != '\r') j++;
                byte term = 0;
                if (j < n)
                {
                    if (t[j] == '\r' && j + 1 < n && t[j + 1] == '\n') { i = j + 2; term = 2; }
                    else { i = j + 1; term = (byte)(t[j] == '\n' ? 1 : 3); }
                }
                else i = n;
                terms[term]++;
                string[] f;
                if (sl == 0)
                {
                    f = new string[] { pool.Get(t, start, j - start) };
                }
                else if (j == start)
                {
                    f = emptyArr;
                }
                else
                {
                    list.Clear();
                    int p = start, spot = -1;
                    if (sl == 1)
                    {
                        for (int q = start; q < j; q++)
                        {
                            if (t[q] == dc)
                            {
                                list.Add(pool.Get(t, p, q - p));
                                spot = q;
                                p = q + 1;
                            }
                        }
                        if (p < j) list.Add(pool.Get(t, p, j - p));
                        else if (spot == j - 1) list.Add("");
                    }
                    else
                    {
                        while (p < j)
                        {
                            spot = t.IndexOf(delim, p, j - p, StringComparison.Ordinal);
                            if (spot < 0) break;
                            list.Add(pool.Get(t, p, spot - p));
                            p = spot + sl;
                        }
                        if (p < j) list.Add(pool.Get(t, p, j - p));
                        else if (spot == j - sl) list.Add("");
                    }
                    f = list.ToArray();
                }
                Rec r = new Rec(f);
                r.RawStart = start; r.RawLen = j - start; r.Term = term; r.Line = line++;
                recs.Add(r);
            }
            if (progress != null) progress(100);
        }
        // クリップボードの文字列（Excel のタブ区切り。改行・タブを含むセルは "..."）→ 行の一覧
        public static List<string[]> ParseClipboard(string text)
        {
            List<string[]> res = new List<string[]>();
            if (string.IsNullOrEmpty(text)) return res;
            List<Rec> recs = new List<Rec>();
            int[] terms = new int[4];
            int a = 0, b = 0;
            if (text.IndexOf('"') >= 0) ParseQuoted(text, '\t', recs, null, terms, ref a, ref b);
            else ParsePlain(text, "\t", recs, null, terms);
            foreach (Rec r in recs) res.Add(r.F.Length == 0 ? new string[] { "" } : r.F);
            return res;
        }
        public static string ClipboardField(string v)
        {
            if (v == null) return "";
            if (v.IndexOfAny(new char[] { '\t', '\r', '\n', '"' }) >= 0) return "\"" + v.Replace("\"", "\"\"") + "\"";
            return v;
        }
    }

    // ------------------------------------------------------------------ JMeter 5.6.3 の読み方の再現
    public sealed class EmuRec
    {
        public int Line; public int Start; public string[] Values; public string Error;
    }
    public static class Jm
    {
        static readonly string[] EmptyStrings = new string[0];
        public static string JavaTrim(string s)
        {
            int a = 0, b = s.Length;
            while (a < b && s[a] <= ' ') a++;
            while (b > a && s[b - 1] <= ' ') b--;
            return s.Substring(a, b - a);
        }
        // JOrphanUtils.split(splittee, splitChar, truncate)
        public static string[] Split(string s, string sep, bool truncate)
        {
            if (s == null || string.IsNullOrEmpty(sep)) return new string[] { s ?? "" };
            int sl = sep.Length;
            string str = s;
            if (truncate)
            {
                string dbl = sep + sep;
                while (str.IndexOf(dbl, StringComparison.Ordinal) >= 0) str = str.Replace(dbl, sep);
                if (str.StartsWith(sep, StringComparison.Ordinal)) str = str.Substring(sl);
                if (str.EndsWith(sep, StringComparison.Ordinal)) str = str.Substring(0, str.Length - sl);
            }
            List<string> r = new List<string>();
            int len = str.Length, start = 0, spot = 0;
            while (start < len && (spot = str.IndexOf(sep, start, StringComparison.Ordinal)) > -1)
            {
                r.Add(spot > 0 ? str.Substring(start, spot - start) : "");
                start = spot + sl;
            }
            if (start < len) r.Add(str.Substring(start));
            else if (spot == len - sl) r.Add("");
            return r.ToArray();
        }
        // CSV Data Set の「変数名」（JOrphanUtils.split(names, ",") → trim）
        public static string[] SplitNames(string names)
        {
            string[] a = Split(names ?? "", ",", true);
            for (int i = 0; i < a.Length; i++) a[i] = JavaTrim(a[i]);
            return a;
        }
        // CSVSaveService.csvReadFile: t[i..] から 1 件を読む。誤りは null を返し、error に理由（plain / embedded / unclosed）。i は誤りの文字の次
        public static string[] CsvRead(string t, ref int i, char delim, out string error)
        {
            error = null;
            int n = t.Length, state = 0;
            List<string> list = new List<string>();
            StringBuilder sb = new StringBuilder();
            bool push = false, eof = true;
            while (i < n)
            {
                char ch = t[i++];
                push = false;
                switch (state)
                {
                    case 0:
                        if (ch == '"') state = 2;
                        else if (ch == delim || ch == '\n' || ch == '\r') push = true;
                        else { sb.Append(ch); state = 1; }
                        break;
                    case 1:
                        if (ch == '"') { error = "plain"; return null; }
                        if (ch == delim || ch == '\n' || ch == '\r') { push = true; state = 0; }
                        else sb.Append(ch);
                        break;
                    case 2:
                        if (ch == '"') state = 3; else sb.Append(ch);
                        break;
                    default:
                        if (ch == '"') { sb.Append('"'); state = 2; }
                        else if (ch == delim || ch == '\n' || ch == '\r') { push = true; state = 0; }
                        else { error = "embedded"; return null; }
                        break;
                }
                if (push)
                {
                    if (ch == '\r' && i < n && t[i] == '\n') i++;
                    list.Add(sb.ToString()); sb.Length = 0;
                    if (ch == '\n' || ch == '\r') { eof = false; break; }
                }
            }
            if (eof)
            {
                if (state == 2) { error = "unclosed"; return null; }
                if (sb.Length > 0 || push || state == 3) list.Add(sb.ToString());
            }
            return list.ToArray();
        }
        static bool EqualsSb(string s, StringBuilder sb)
        {
            if (s.Length != sb.Length) return false;
            for (int k = 0; k < s.Length; k++) if (s[k] != sb[k]) return false;
            return true;
        }
        static void EmitField(string t, int fStart, int fLen, bool useSb, StringBuilder sb, string[] expect, ref int col, ref bool matched, ref bool capturing, List<string> list)
        {
            if (matched)
            {
                bool eq = (col < expect.Length) && (useSb ? EqualsSb(expect[col], sb) : (expect[col].Length == fLen && string.CompareOrdinal(t, fStart, expect[col], 0, fLen) == 0));
                if (eq)
                {
                    if (capturing) list.Add(expect[col]);
                }
                else
                {
                    matched = false;
                    if (!capturing)
                    {
                        capturing = true;
                        list.Clear();
                        for (int k = 0; k < col; k++) list.Add(expect[k]);
                    }
                    list.Add(useSb ? sb.ToString() : (fLen == 0 ? "" : t.Substring(fStart, fLen)));
                }
            }
            else
            {
                list.Add(useSb ? sb.ToString() : (fLen == 0 ? "" : t.Substring(fStart, fLen)));
            }
            col++;
        }
        // 高速ストリーム版 CSVSaveService.csvReadFile（expect と一致する行では文字列・配列を確保しない）
        public static void CsvReadStream(string t, ref int i, char delim, string[] expect, bool needValues, List<string> list, StringBuilder sb, out string[] values, out bool matchedExpect, out string error, out int breaks)
        {
            error = null;
            breaks = 0;
            int n = t.Length, state = 0, col = 0;
            bool matched = expect != null;
            bool capturing = needValues || !matched;
            if (capturing) list.Clear();
            sb.Length = 0;
            int fStart = i, fLen = 0;
            bool useSb = false, push = false, eof = true;
            while (i < n)
            {
                char ch = t[i++];
                push = false;
                switch (state)
                {
                    case 0:
                        if (ch == '"') { state = 2; fStart = i; useSb = false; }
                        else if (ch == delim || ch == '\n' || ch == '\r') { push = true; fStart = i - 1; fLen = 0; useSb = false; }
                        else { state = 1; fStart = i - 1; useSb = false; }
                        break;
                    case 1:
                        if (ch == '"') { error = "plain"; matchedExpect = false; values = EmptyStrings; return; }
                        if (ch == delim || ch == '\n' || ch == '\r') { push = true; state = 0; fLen = (i - 1) - fStart; }
                        break;
                    case 2:
                        if (ch == '"') { state = 3; if (!useSb) fLen = (i - 1) - fStart; }
                        else
                        {
                            if (ch == '\n' || (ch == '\r' && (i >= n || t[i] != '\n'))) breaks++;
                            if (useSb) sb.Append(ch);
                        }
                        break;
                    default:
                        if (ch == '"')
                        {
                            if (!useSb) { sb.Length = 0; sb.Append(t, fStart, fLen); useSb = true; }
                            sb.Append('"');
                            state = 2;
                        }
                        else if (ch == delim || ch == '\n' || ch == '\r') { push = true; state = 0; }
                        else { error = "embedded"; matchedExpect = false; values = EmptyStrings; return; }
                        break;
                }
                if (push)
                {
                    bool isEol = (ch == '\n' || ch == '\r');
                    if (isEol)
                    {
                        if (ch == '\r' && i < n && t[i] == '\n') i++;
                        breaks++;
                    }
                    EmitField(t, fStart, fLen, useSb, sb, expect, ref col, ref matched, ref capturing, list);
                    sb.Length = 0; useSb = false; fLen = 0; fStart = i;
                    if (isEol) { eof = false; break; }
                }
            }
            if (eof)
            {
                if (state == 2) { error = "unclosed"; matchedExpect = false; values = EmptyStrings; return; }
                if (state == 1) EmitField(t, fStart, n - fStart, false, sb, expect, ref col, ref matched, ref capturing, list);
                else if (state == 3) EmitField(t, fStart, fLen, useSb, sb, expect, ref col, ref matched, ref capturing, list);
                else if (push) EmitField(t, n, 0, false, sb, expect, ref col, ref matched, ref capturing, list);
            }
            matchedExpect = matched && expect != null && col == expect.Length;
            if (matchedExpect) values = needValues ? (string[])expect.Clone() : expect;
            else if (capturing) values = list.Count == 0 ? EmptyStrings : list.ToArray();
            else if (col == 0) values = EmptyStrings;
            else { values = new string[col]; Array.Copy(expect, values, col); }
        }
        // 高速ストリーム版 readLine + JOrphanUtils.split（expect と一致する行では文字列・配列を確保しない）
        public static void SplitStream(string t, ref int i, string delim, string[] expect, bool needValues, List<string> list, out string[] values, out bool matchedExpect, out int breaks)
        {
            int n = t.Length, start = i, j = i;
            while (j < n && t[j] != '\n' && t[j] != '\r') j++;
            if (j < n)
            {
                if (t[j] == '\r' && j + 1 < n && t[j + 1] == '\n') i = j + 2;
                else i = j + 1;
                breaks = 1;
            }
            else { i = n; breaks = 0; }
            int sl = string.IsNullOrEmpty(delim) ? 0 : delim.Length;
            if (sl == 0)
            {
                int fLen = j - start;
                matchedExpect = expect != null && expect.Length == 1 && expect[0].Length == fLen && string.CompareOrdinal(t, start, expect[0], 0, fLen) == 0;
                if (matchedExpect) values = needValues ? (string[])expect.Clone() : expect;
                else values = new string[] { fLen == 0 ? "" : t.Substring(start, fLen) };
                return;
            }
            if (j == start)
            {
                matchedExpect = expect != null && expect.Length == 0;
                values = EmptyStrings;
                return;
            }
            bool matched = expect != null;
            bool capturing = needValues || !matched;
            if (capturing) list.Clear();
            int col = 0, p = start, spot = -1;
            if (sl == 1)
            {
                char dc = delim[0];
                for (int q = start; q < j; q++)
                {
                    if (t[q] == dc)
                    {
                        EmitField(t, p, q - p, false, null, expect, ref col, ref matched, ref capturing, list);
                        spot = q;
                        p = q + 1;
                    }
                }
                if (p < j) EmitField(t, p, j - p, false, null, expect, ref col, ref matched, ref capturing, list);
                else if (spot == j - 1) EmitField(t, j, 0, false, null, expect, ref col, ref matched, ref capturing, list);
            }
            else
            {
                while (p < j)
                {
                    spot = t.IndexOf(delim, p, j - p, StringComparison.Ordinal);
                    if (spot < 0) break;
                    EmitField(t, p, spot - p, false, null, expect, ref col, ref matched, ref capturing, list);
                    p = spot + sl;
                }
                if (p < j) EmitField(t, p, j - p, false, null, expect, ref col, ref matched, ref capturing, list);
                else if (spot == j - sl) EmitField(t, j, 0, false, null, expect, ref col, ref matched, ref capturing, list);
            }
            matchedExpect = matched && expect != null && col == expect.Length;
            if (matchedExpect) values = needValues ? (string[])expect.Clone() : expect;
            else if (capturing) values = list.Count == 0 ? EmptyStrings : list.ToArray();
            else if (col == 0) values = EmptyStrings;
            else { values = new string[col]; Array.Copy(expect, values, col); }
        }
        // BufferedReader.readLine（\r\n・\n・\r）。終わりは null
        public static string ReadLine(string t, ref int i)
        {
            int n = t.Length;
            if (i >= n) return null;
            int j = i;
            while (j < n && t[j] != '\n' && t[j] != '\r') j++;
            string s = t.Substring(i, j - i);
            if (j < n && t[j] == '\r' && j + 1 < n && t[j + 1] == '\n') i = j + 2;
            else i = Math.Min(n, j + 1);
            return s;
        }
        // t[a..b) の改行の数（\r\n は 1 つ）
        public static int Breaks(string t, int a, int b)
        {
            int c = 0, end = Math.Min(b, t.Length);
            for (int k = a; k < end; k++)
            {
                char ch = t[k];
                if (ch == '\n') c++;
                else if (ch == '\r' && (k + 1 >= end || t[k + 1] != '\n')) c++;
            }
            return c;
        }
        // CSV Data Set（FileServer + CSVDataSet.iterationStart）が 1 周目に読む内容。fatal = テストを開始できない誤り
        public static List<EmuRec> Emulate(string t, ReadSettings s, out string[] names, out string fatal, out int dataLine)
        {
            List<EmuRec> res = new List<EmuRec>();
            fatal = null;
            names = new string[0];
            int i = 0, line = 1;
            char dc = s.DelimChar;
            string dt = s.DelimText;
            if (s.NamesFromHeader)
            {
                string header = ReadLine(t, ref i);
                if (header == null) { fatal = "empty"; dataLine = 1; return res; }
                int k = 0;
                string err;
                string[] f = CsvRead(header, ref k, dc, out err);
                if (f == null) { fatal = "header_quote"; dataLine = 2; return res; }
                names = new string[f.Length];
                for (int x = 0; x < f.Length; x++) names[x] = JavaTrim(f[x]);
                line += Breaks(t, 0, i);
            }
            else
            {
                names = SplitNames(s.VariableNames);
                if (s.IgnoreFirstLine && ReadLine(t, ref i) != null) line += Breaks(t, 0, i);
            }
            dataLine = line;
            int n = t.Length;
            List<string> fList = new List<string>(16);
            StringBuilder fSb = new StringBuilder(128);
            while (i < n)
            {
                int start = i, rowLine = line, brk;
                string[] v;
                bool dummy;
                string err = null;
                if (s.Quoted) CsvReadStream(t, ref i, dc, null, true, fList, fSb, out v, out dummy, out err, out brk);
                else SplitStream(t, ref i, dt, null, true, fList, out v, out dummy, out brk);
                line += brk;
                res.Add(new EmuRec { Line = rowLine, Start = start, Values = v, Error = err });
            }
            return res;
        }
    }

    // ------------------------------------------------------------------ JSON の形式の確認（値が { / [ で始まる場合）
    public static class Json
    {
        public static bool LooksLike(string v)
        {
            for (int i = 0; i < v.Length; i++)
            {
                char c = v[i];
                if (c == ' ' || c == '\t' || c == '\r' || c == '\n') continue;
                return c == '{' || c == '[';
            }
            return false;
        }
        // -1 = 正しい。それ以外は誤りの位置（0 から）
        public static int Check(string s)
        {
            int i = 0;
            Ws(s, ref i);
            if (!Value(s, ref i, 0)) return Math.Min(i, s.Length);
            Ws(s, ref i);
            return i == s.Length ? -1 : i;
        }
        static void Ws(string s, ref int i) { while (i < s.Length && (s[i] == ' ' || s[i] == '\t' || s[i] == '\n' || s[i] == '\r')) i++; }
        static bool Value(string s, ref int i, int depth)
        {
            if (depth > 500 || i >= s.Length) return false;
            char c = s[i];
            if (c == '{')
            {
                i++; Ws(s, ref i);
                if (i < s.Length && s[i] == '}') { i++; return true; }
                while (true)
                {
                    Ws(s, ref i);
                    if (i >= s.Length || s[i] != '"' || !Str(s, ref i)) return false;
                    Ws(s, ref i);
                    if (i >= s.Length || s[i] != ':') return false;
                    i++; Ws(s, ref i);
                    if (!Value(s, ref i, depth + 1)) return false;
                    Ws(s, ref i);
                    if (i >= s.Length) return false;
                    if (s[i] == ',') { i++; continue; }
                    if (s[i] == '}') { i++; return true; }
                    return false;
                }
            }
            if (c == '[')
            {
                i++; Ws(s, ref i);
                if (i < s.Length && s[i] == ']') { i++; return true; }
                while (true)
                {
                    Ws(s, ref i);
                    if (!Value(s, ref i, depth + 1)) return false;
                    Ws(s, ref i);
                    if (i >= s.Length) return false;
                    if (s[i] == ',') { i++; continue; }
                    if (s[i] == ']') { i++; return true; }
                    return false;
                }
            }
            if (c == '"') return Str(s, ref i);
            if (c == 't') return Lit(s, ref i, "true");
            if (c == 'f') return Lit(s, ref i, "false");
            if (c == 'n') return Lit(s, ref i, "null");
            return Num(s, ref i);
        }
        static bool Lit(string s, ref int i, string w)
        {
            if (string.CompareOrdinal(s, i, w, 0, w.Length) != 0) return false;
            i += w.Length; return true;
        }
        static bool Str(string s, ref int i)
        {
            i++;
            while (i < s.Length)
            {
                char c = s[i++];
                if (c == '"') return true;
                if (c == '\\')
                {
                    if (i >= s.Length) return false;
                    char e = s[i++];
                    if (e == 'u')
                    {
                        for (int k = 0; k < 4; k++) { if (i >= s.Length || !Uri.IsHexDigit(s[i])) return false; i++; }
                    }
                    else if ("\"\\/bfnrt".IndexOf(e) < 0) return false;
                }
                else if (c < 0x20) { i--; return false; }
            }
            return false;
        }
        static bool Num(string s, ref int i)
        {
            int st = i;
            if (i < s.Length && s[i] == '-') i++;
            if (i >= s.Length) return false;
            if (s[i] == '0') i++;
            else if (s[i] >= '1' && s[i] <= '9') { while (i < s.Length && char.IsDigit(s[i]) && s[i] < 128) i++; }
            else return false;
            if (i < s.Length && s[i] == '.') { i++; int d = i; while (i < s.Length && s[i] >= '0' && s[i] <= '9') i++; if (i == d) return false; }
            if (i < s.Length && (s[i] == 'e' || s[i] == 'E'))
            {
                i++;
                if (i < s.Length && (s[i] == '+' || s[i] == '-')) i++;
                int d = i; while (i < s.Length && s[i] >= '0' && s[i] <= '9') i++;
                if (i == d) return false;
            }
            return i > st;
        }
    }

    // ------------------------------------------------------------------ 確認の結果
    public sealed class Loc
    {
        public int Rec; public int Col; public int Line; public string Note;
        public Loc(int rec, int col, int line, string note) { Rec = rec; Col = col; Line = line; Note = note; }
    }
    public sealed class Issue
    {
        public int Level;            // 2 エラー / 1 警告 / 0 情報
        public string Code = "";
        public string Title = "";
        public string Detail = "";
        public string FixCode;       // null = 修正案なし
        public string FixText = "";
        public bool FixDefault;
        public int Count;
        public List<Loc> Locs = new List<Loc>();
        public List<int> AllRecs = new List<int>();
        public string LevelText { get { return Level >= 2 ? "エラー" : (Level == 1 ? "警告" : "情報"); } }
        public void Add(int rec, int col, int line, string note)
        {
            Count++;
            if (Locs.Count < 5000) Locs.Add(new Loc(rec, col, line, note));
            if (rec >= 0 && (AllRecs.Count == 0 || AllRecs[AllRecs.Count - 1] != rec)) AllRecs.Add(rec);
        }
        public string Where(int headerOffset)
        {
            if (Locs.Count == 0) return "ファイル全体";
            List<string> parts = new List<string>();
            int shown = 0;
            HashSet<int> seen = new HashSet<int>();
            bool header = false;
            if (AllRecs.Count > 0)
            {
                foreach (int rec in AllRecs)
                {
                    if (rec < 0) continue;
                    if (rec < headerOffset) { header = true; continue; }
                    if (!seen.Add(rec)) continue;
                    if (shown < 5) parts.Add((rec - headerOffset + 1).ToString("N0"));
                    shown++;
                }
            }
            else
            {
                foreach (Loc l in Locs)
                {
                    if (l.Rec < 0) continue;
                    if (l.Rec < headerOffset) { header = true; continue; }
                    if (!seen.Add(l.Rec)) continue;
                    if (shown < 5) parts.Add((l.Rec - headerOffset + 1).ToString("N0"));
                    shown++;
                }
            }
            string s = "";
            if (header) s = "1 行目（見出し）";
            if (parts.Count > 0)
            {
                if (s.Length > 0) s += "、";
                s += "データ " + string.Join(", ", parts.ToArray()) + " 行目";
                if (shown > parts.Count) s += " ほか " + (shown - parts.Count).ToString("N0") + " 行";
            }
            return s.Length > 0 ? s : "ファイル全体";
        }
    }
    public sealed class CheckResult
    {
        public List<Issue> Issues = new List<Issue>();
        public string[] Names = new string[0];
        public List<EmuRec> Emu = new List<EmuRec>();
        public int EmuCount;
        public string Fatal;
        public int DataLine;
        public int Errors { get { int n = 0; foreach (Issue i in Issues) if (i.Level >= 2) n++; return n; } }
        public int Warnings { get { int n = 0; foreach (Issue i in Issues) if (i.Level == 1) n++; return n; } }
        public int Infos { get { int n = 0; foreach (Issue i in Issues) if (i.Level == 0) n++; return n; } }
    }

    // ------------------------------------------------------------------ 保存前の確認（JMeter が意図どおりに変数へ設定するか）
    public static class Validator
    {
        static readonly Regex BadName = new Regex("[\\x00-\\x20\\u3000,\"$\\{\\}\\\\]");
        public const int MaxStoredEmu = 5000;

        public static CheckResult Run(CsvDoc d, Output o)
        {
            return Run(d, o, null, null);
        }
        public static CheckResult Run(CsvDoc d, Output o, Action<int> progress, Func<bool> isCancelled)
        {
            CheckResult cr = new CheckResult();
            Dictionary<string, Issue> map = new Dictionary<string, Issue>();
            ReadSettings s = d.S;
            int off = d.HeaderOffset;
            Func<string, int, string, string, Issue> get = (code, level, title, detail) =>
            {
                Issue x;
                if (!map.TryGetValue(code, out x)) { x = new Issue { Code = code, Level = level, Title = title, Detail = detail }; map[code] = x; cr.Issues.Add(x); }
                return x;
            };

            if (!string.IsNullOrEmpty(d.DecodeWarning))
                get("E_LOSSY", 2, "読み込めなかった文字があります", d.DecodeWarning + "。元のファイルを、正しい文字コード（UTF-8 など）で保存し直してから開いてください。").Count++;

            CheckEncoding(d, o, get);
            if (isCancelled != null && isCancelled()) return null;
            if (progress != null) progress(15);

            // JMeter の読み方を再現（見出し部）
            string t = o.Text;
            int textLen = t.Length, i = 0, line = 1;
            char dc = s.DelimChar;
            string dt = s.DelimText;
            string[] names = new string[0];
            string fatal = null;
            if (s.NamesFromHeader)
            {
                string header = Jm.ReadLine(t, ref i);
                if (header == null)
                {
                    fatal = "empty";
                    cr.Names = names; cr.Fatal = fatal; cr.DataLine = 1;
                    get("E_EMPTY", 2, "ファイルが空です", "変数名を 1 行目から読む設定のため、JMeter は変数名を読み取れず、テストを開始できません（Could not read file header line）。1 行目に変数名、2 行目以降にデータを入れてください。").Count++;
                    Sort(cr); return cr;
                }
                int k = 0;
                string herr;
                string[] hf = Jm.CsvRead(header, ref k, dc, out herr);
                if (hf == null)
                {
                    fatal = "header_quote";
                    cr.DataLine = 2;
                }
                else
                {
                    names = new string[hf.Length];
                    for (int x = 0; x < hf.Length; x++) names[x] = Jm.JavaTrim(hf[x]);
                    line += Jm.Breaks(t, 0, i);
                }
            }
            else
            {
                names = Jm.SplitNames(s.VariableNames);
                if (s.IgnoreFirstLine && Jm.ReadLine(t, ref i) != null) line += Jm.Breaks(t, 0, i);
            }
            cr.Names = names; cr.Fatal = fatal;
            if (fatal != "header_quote") cr.DataLine = line;
            if (fatal == "header_quote")
            {
                Issue x = get("E_HEADER_QUOTE", 2, "1 行目（変数名）の引用符の使い方が正しくありません",
                    "JMeter は 1 行目を変数名として読むとき引用符（\"）を解釈するため、変数名を読み取れず、テストを開始できません（Could not split CSV header line）。");
                x.FixCode = "HEADER_STRIP_QUOTES"; x.FixText = "変数名から引用符（\"）を取り除く"; x.FixDefault = true;
                x.Add(0, -1, 1, null);
                names = d.VarNames;
                cr.Names = names;
            }
            int nv = names.Length;

            // 変数名
            if (nv == 0)
                get("E_NO_VARS", 2, "変数名がありません", s.NamesFromHeader ? "1 行目（変数名）が空のため、JMeter はどの変数にも値を設定しません。1 行目に変数名を入れてください。" : "CSV Data Set の「変数名」が空です。").Count++;
            else
            {
                List<string> empty = new List<string>(), dup = new List<string>(), bad = new List<string>();
                HashSet<string> seen = new HashSet<string>();
                for (int c = 0; c < nv; c++)
                {
                    string nm = names[c];
                    if (nm.Length == 0) { empty.Add((c + 1).ToString()); continue; }
                    if (!seen.Add(nm) && !dup.Contains("「" + nm + "」")) dup.Add("「" + nm + "」");
                    if (BadName.IsMatch(nm)) bad.Add("「" + nm.Replace("\t", "\\t") + "」");
                }
                if (empty.Count > 0)
                {
                    Issue x = get("W_NAME_EMPTY", 1, "空の変数名があります（" + string.Join(", ", empty.ToArray()) + " 列目）",
                        "変数名が空の列の値は、どの変数にも設定されません。区切り文字が余分でないか、変数名を入れ忘れていないかを確認してください。");
                    x.Add(off > 0 ? 0 : -1, int.Parse(empty[0]) - 1, 1, null);
                }
                if (dup.Count > 0)
                    get("W_NAME_DUP", 1, "変数名が重複しています: " + string.Join(", ", dup.ToArray()),
                        "同じ名前の変数は、後の列の値で上書きされます。").Add(off > 0 ? 0 : -1, -1, 1, null);
                if (bad.Count > 0)
                    get("W_NAME_CHAR", 1, "${変数名} で参照できない文字を含む変数名があります: " + string.Join(", ", bad.ToArray()),
                        "空白・カンマ・\" $ { } \\ などを含む変数名は ${変数名} で参照できません。区切り文字の設定（" + ReadSettings.DelimName(s.Delimiter) + "）がファイルと合っているかも確認してください。").Add(off > 0 ? 0 : -1, -1, 1, null);
            }
            if (s.Quoted && s.DelimText.Length > 1)
                get("W_DELIM_MULTI", 1, "区切り文字が 2 文字以上です", "引用符を解釈する設定では、JMeter は区切り文字の先頭の 1 文字（" + s.DelimChar + "）だけを使います。").Count++;

            if (fatal == "header_quote") { Sort(cr); return cr; }

            // 引用符を解釈しない設定で、区切り文字・改行を含む値
            int nrec = d.Recs.Count;
            bool[] specialArr = null;
            if (!s.Quoted)
            {
                Issue x = null;
                for (int rIdx = off; rIdx < nrec; rIdx++)
                {
                    Rec r = d.Recs[rIdx];
                    string[] rf = r.F;
                    for (int c = 0; c < rf.Length; c++)
                    {
                        if (!d.HasSpecial(rf[c])) continue;
                        if (x == null)
                        {
                            x = get("E_SPECIAL", 2, "改行・区切り文字を含む値があります",
                                "引用符を解釈しない設定（" + ReadSettings.DelimName(s.Delimiter) + "区切り）では、値の中の改行・区切り文字で列や行が分かれて読まれ、変数がずれます。");
                            x.FixCode = "REPLACE_SPECIAL"; x.FixText = "値の中の改行・区切り文字（" + ReadSettings.DelimName(s.Delimiter) + "）を半角スペースに置き換える"; x.FixDefault = true;
                        }
                        if (specialArr == null) specialArr = new bool[nrec];
                        x.Add(rIdx, c, o.RecLine[rIdx], null);
                        specialArr[rIdx] = true;
                    }
                }
            }

            // 1 件ずつストリームで JMeter の読み方を再現し、表で見えている値と照らし合わせる
            bool[] aligned = new bool[nrec];
            bool[] quoteArr = null;
            Issue blank = null, blank1 = null, fewer = null, extra = null, quote = null, unclosed = null, split = null, mismatch = null;
            bool extraNonEmpty = false;
            int firstData = -1;
            int nextOwner = off;
            List<string> fList = new List<string>(Math.Max(16, nv + 4));
            StringBuilder fSb = new StringBuilder(128);
            int stepCount = 0;
            while (i < textLen)
            {
                if ((stepCount & 4095) == 0)
                {
                    if (isCancelled != null && isCancelled()) return null;
                    if (progress != null && textLen > 0) progress(15 + (int)(i * 65L / textLen));
                }
                stepCount++;
                int start = i, rowLine = line;
                int owner;
                if (nextOwner < nrec && o.RecLine[nextOwner] == rowLine && o.RecStart[nextOwner] == start) owner = nextOwner;
                else owner = o.RecAtLine(rowLine);
                if (owner < 0) owner = 0;
                nextOwner = owner + 1;

                bool atStart = owner < nrec && o.RecLine[owner] == rowLine && !aligned[owner] && o.RecStart[owner] == start;
                bool isSpecial = specialArr != null && owner < nrec && specialArr[owner];
                bool needEmu = cr.Emu.Count < MaxStoredEmu;
                string[] expect = (atStart && owner >= off && !isSpecial) ? d.Recs[owner].F : null;
                string[] v;
                bool matchedExpect;
                string err = null;
                int brk;
                if (s.Quoted) Jm.CsvReadStream(t, ref i, dc, expect, needEmu, fList, fSb, out v, out matchedExpect, out err, out brk);
                else Jm.SplitStream(t, ref i, dt, expect, needEmu, fList, out v, out matchedExpect, out brk);
                line += brk;
                cr.EmuCount++;
                if (needEmu) cr.Emu.Add(new EmuRec { Line = rowLine, Start = start, Values = v, Error = err });

                if (owner < off)
                {
                    if (split == null) split = NewSplit(get, s);
                    split.Add(owner, -1, rowLine, "1 行目（見出し）の続きがデータとして読まれます");
                    continue;
                }
                if (atStart) aligned[owner] = true;
                if (err != null)
                {
                    if (quoteArr == null) quoteArr = new bool[nrec];
                    quoteArr[owner] = true;
                    if (err == "unclosed")
                    {
                        if (unclosed == null)
                        {
                            unclosed = get("E_UNCLOSED", 2, "閉じていない引用符（\"）があります",
                                "JMeter はファイルの最後までを 1 つの値として読もうとして読み取りに失敗し、変数の値が <EOF> になります（以降の行は読まれません）。");
                            unclosed.FixCode = "REQUOTE"; unclosed.FixText = "表に表示している値のまま、正しい引用符の形式で書き直す（内容を確認してください）"; unclosed.FixDefault = true;
                        }
                        unclosed.Add(owner, -1, rowLine, null);
                    }
                    else
                    {
                        if (quote == null)
                        {
                            quote = get("E_QUOTE", 2, "引用符（\"）の使い方が正しくない行があります",
                                "JMeter はその行を読めず（Cannot have quote-char in plain field など）、変数の値が <EOF> になり、行の残りの部分が次の 1 回分として読まれます。値に区切り文字・\"・改行を含む場合は値全体を \"…\" で囲み、値の中の \" は \"\" と書きます。");
                            quote.FixCode = "REQUOTE"; quote.FixText = "表に表示している値のまま、正しい引用符の形式で書き直す（内容を確認してください）"; quote.FixDefault = true;
                        }
                        quote.Add(owner, -1, rowLine, null);
                    }
                    continue;
                }
                if (!atStart)
                {
                    if ((quoteArr != null && quoteArr[owner]) || isSpecial) continue;
                    if (split == null) split = NewSplit(get, s);
                    split.Add(owner, -1, rowLine, "値の途中から別の 1 回分として読まれます");
                    continue;
                }
                if (firstData < 0) firstData = owner;
                Rec r = d.Recs[owner];
                bool blankLine = v.Length == 0 || (v.Length == 1 && v[0].Length == 0 && (start >= textLen || t[start] == '\r' || t[start] == '\n'));
                if (blankLine)
                {
                    if (v.Length == 0 || nv > 1)
                    {
                        if (blank == null)
                        {
                            blank = get("E_BLANK", 2, "空行があります",
                                s.Quoted ? "JMeter は空行も 1 回分のデータとして読み、1 列目の変数が空になり、ほかの変数は前の行の値のままになります（ファイルの最後の空行も同じです）。"
                                         : "JMeter は空行も 1 回分のデータとして読み、すべての変数の値が <EOF> になります（ファイルの最後の空行も同じです）。");
                            blank.FixCode = "DELETE_BLANK"; blank.FixText = "空行を削除する"; blank.FixDefault = true;
                        }
                        blank.Add(owner, -1, rowLine, null);
                    }
                    else
                    {
                        if (blank1 == null)
                        {
                            blank1 = get("W_BLANK_1COL", 1, "空行があります（空の値として読まれます）",
                                "変数が 1 個のファイルでは、JMeter は空行を「空の値」の 1 回分として読みます。意図した空の値でなければ削除してください。");
                            blank1.FixCode = "DELETE_BLANK1"; blank1.FixText = "空行を削除する"; blank1.FixDefault = false;
                        }
                        blank1.Add(owner, -1, rowLine, null);
                    }
                    continue;
                }
                if (!matchedExpect && !isSpecial && !SameValues(v, r.F, s.Quoted))
                {
                    if (mismatch == null)
                    {
                        mismatch = get("E_MISMATCH", 2, "表の値と、JMeter が読む値が違う行があります",
                            "書き出した内容を JMeter と同じ規則で読むと、表に表示している値と違う値になります。");
                        if (s.Quoted) { mismatch.FixCode = "REQUOTE"; mismatch.FixText = "表に表示している値のまま、正しい形式で書き直す"; mismatch.FixDefault = true; }
                    }
                    mismatch.Add(owner, -1, rowLine, "JMeter が読む値: " + Preview(v));
                }
                if (isSpecial) continue;    // 列の数の違いは、改行・区切り文字を含む値が原因（E_SPECIAL で示す）
                if (nv > 0 && v.Length < nv)
                {
                    if (fewer == null)
                    {
                        fewer = get("E_FEWER", 2, "列が足りない行があります",
                            "足りない列の変数には値が設定されず、前の行（前の回）の値のままになります。区切り文字が抜けていないかを確認してください。");
                        fewer.FixCode = "PAD_COLS"; fewer.FixText = "足りない列を空欄で補う（変数の値は空になります）"; fewer.FixDefault = true;
                    }
                    fewer.Add(owner, v.Length, rowLine, v.Length + " 列 / 変数 " + nv + " 個");
                }
                else if (nv > 0 && v.Length > nv)
                {
                    if (extra == null) extra = get("W_EXTRA", 1, "変数の数（" + nv + " 個）より列が多い行があります", "");
                    for (int c = nv; c < v.Length; c++) if (v[c].Length > 0) { extraNonEmpty = true; break; }
                    extra.Add(owner, nv, rowLine, v.Length + " 列 / 変数 " + nv + " 個");
                }
            }
            if (extra != null)
            {
                if (extraNonEmpty)
                    extra.Detail = "変数名の無い列の値は JMeter に読まれません。区切り文字が値の中に含まれていないか、変数名が足りないかを確認してください（値が入っているため自動では削除しません）。";
                else
                {
                    extra.Detail = "余分な列はすべて空です（行末の余分な区切り文字など）。JMeter には読まれません。";
                    extra.FixCode = "TRIM_EXTRA"; extra.FixText = "余分な空の列を削除する"; extra.FixDefault = true;
                }
            }
            // 読まれなかった件（前の件の閉じていない引用符などに飲み込まれた）
            for (int rIdx = off; rIdx < nrec; rIdx++)
            {
                if (aligned[rIdx] || (quoteArr != null && quoteArr[rIdx]) || (specialArr != null && specialArr[rIdx])) continue;
                if (unclosed != null || quote != null)
                {
                    Issue q = unclosed ?? quote;
                    q.Add(rIdx, -1, o.RecLine[rIdx], "前の値の一部として読まれます");
                    continue;
                }
                if (split == null) split = NewSplit(get, s);
                split.Add(rIdx, -1, o.RecLine[rIdx], "前の行の値の一部として読まれます");
            }
            if (cr.EmuCount == 0 && nv > 0)
                get("E_NO_DATA", 2, "データ行がありません", "JMeter は変数に値を設定できず、変数の値が <EOF> になります。2 行目以降に 1 回分ずつデータを入れてください。").Count++;

            // 変数名を指定した設定で、1 行目の扱い
            if (!s.NamesFromHeader && nv > 0)
            {
                if (!s.IgnoreFirstLine && firstData >= 0)
                {
                    Rec r0 = d.Recs[firstData];
                    if (SameNames(r0.F, names))
                    {
                        Issue x = get("W_HEADER_AS_DATA", 1, "1 行目の見出しがデータとして読まれます",
                            "1 行目が変数名と同じ見出しですが、「1 行目を読み飛ばす」（ignoreFirstLine）が False のため、1 回目のリクエストに見出しの文字列が送られます。JMX の ignoreFirstLine を True にするか、1 行目を削除してください。");
                        x.FixCode = "DELETE_FIRST"; x.FixText = "1 行目（見出し）を削除する"; x.FixDefault = false;
                        x.Add(firstData, -1, o.RecLine[firstData], null);
                    }
                }
                else if (s.IgnoreFirstLine && off == 1 && d.Recs.Count > 0)
                {
                    string[] h = d.Recs[0].F;
                    if (!SameNames(h, names))
                    {
                        string[] ht = new string[h.Length];
                        for (int k = 0; k < h.Length; k++) ht[k] = Jm.JavaTrim(h[k]);
                        Issue x = get("W_HEADER_DIFF", 1, "ファイルの 1 行目と、JMX の変数名が違います",
                            "JMeter は 1 行目を読み飛ばし、JMX の変数名（" + string.Join(",", names) + "）を使います。ファイルの 1 行目: " + Preview(ht) + "。列の順番が合っているかを確認してください。");
                        x.Add(0, -1, 1, null);
                    }
                }
            }

            if (progress != null) progress(82);
            // 前後の空白・JSON
            Issue sp = null, js = null;
            int jsonChecked = 0;
            for (int rIdx = off; rIdx < nrec; rIdx++)
            {
                if ((rIdx & 4095) == 0)
                {
                    if (isCancelled != null && isCancelled()) return null;
                    if (progress != null && nrec > 0) progress(82 + (int)(rIdx * 18L / nrec));
                }
                Rec r = d.Recs[rIdx];
                string[] rf = r.F;
                for (int c = 0; c < rf.Length; c++)
                {
                    string v = rf[c];
                    int vLen = v.Length;
                    if (vLen == 0) continue;
                    char c0 = v[0];
                    if (CsvDoc.IsSpace(c0) || CsvDoc.IsSpace(v[vLen - 1]))
                    {
                        if (sp == null)
                        {
                            sp = get("I_SPACES", 0, "前後に空白がある値があります", "JMeter は前後の空白も値として読み、そのまま送ります（意図した空白であれば問題ありません）。");
                            sp.FixCode = "TRIM_SPACES"; sp.FixText = "値の前後の空白を削除する"; sp.FixDefault = false;
                        }
                        sp.Add(rIdx, c, o.RecLine[rIdx], null);
                    }
                    if (jsonChecked < 200000 && (c0 == '{' || c0 == '[' || c0 == ' ' || c0 == '\t' || c0 == '\r' || c0 == '\n') && Json.LooksLike(v) && v.IndexOf("${", StringComparison.Ordinal) < 0)
                    {
                        jsonChecked++;
                        int pos = Json.Check(v);
                        if (pos >= 0)
                        {
                            if (js == null) js = get("W_JSON", 1, "JSON の形式が正しくない値があります",
                                "{ または [ で始まる値を JSON として確かめた結果です。リクエストの本文に使う場合、API がエラーを返すことがあります（JSON でない値であれば問題ありません）。");
                            js.Add(rIdx, c, o.RecLine[rIdx], (pos + 1) + " 文字目付近");
                        }
                    }
                }
            }
            Sort(cr);
            if (progress != null) progress(100);
            return cr;
        }

        static Issue NewSplit(Func<string, int, string, string, Issue> get, ReadSettings s)
        {
            Issue x = get("E_SPLIT", 2, "1 行が複数の回に分かれて読まれる箇所があります",
                "値の中の改行・区切り文字・引用符によって、JMeter では表の 1 行が 2 回分以上に分かれて読まれます。");
            if (s.Quoted) { x.FixCode = "REQUOTE"; x.FixText = "表に表示している値のまま、正しい形式で書き直す"; x.FixDefault = true; }
            return x;
        }
        static bool SameValues(string[] v, string[] f, bool quoted)
        {
            if (quoted && f.Length == 0) f = new string[] { "" };
            if (v.Length != f.Length) return false;
            for (int i = 0; i < v.Length; i++) if (!string.Equals(v[i], f[i])) return false;
            return true;
        }
        static bool SameNames(string[] f, string[] names)
        {
            if (f.Length != names.Length) return false;
            for (int i = 0; i < f.Length; i++) if (!string.Equals(Jm.JavaTrim(f[i]), names[i], StringComparison.OrdinalIgnoreCase)) return false;
            return true;
        }
        public static string Preview(string[] v)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < v.Length && i < 8; i++)
            {
                if (i > 0) sb.Append(" | ");
                string x = v[i].Replace("\r", "").Replace("\n", "↵").Replace("\t", "→");
                if (x.Length > 30) x = x.Substring(0, 30) + "…";
                sb.Append(x);
            }
            if (v.Length > 8) sb.Append(" | …");
            if (v.Length == 0) sb.Append("（値なし）");
            return sb.ToString();
        }
        static void Sort(CheckResult cr)
        {
            List<Issue> a = cr.Issues;
            for (int i = 1; i < a.Count; i++)
            {
                Issue x = a[i]; int j = i - 1;
                while (j >= 0 && a[j].Level < x.Level) { a[j + 1] = a[j]; j--; }
                a[j + 1] = x;
            }
        }

        // ストリーム単位でバイト列または文字列を検証し、全文文字列の二重確保を避ける
        static bool VerifyStreamBytes(byte[] b, string text, Encoding je, string javaNorm, bool lenient, out int mismatchPos)
        {
            mismatchPos = -1;
            int start = (b.Length >= 3 && b[0] == 0xEF && b[1] == 0xBB && b[2] == 0xBF) ? 3 : 0;
            Encoding decEnc = je;
            if ((javaNorm == "UTF-16" || javaNorm == "UTF16") && b.Length >= 2 && ((b[0] == 0xFE && b[1] == 0xFF) || (b[0] == 0xFF && b[1] == 0xFE)))
            {
                if (b[0] == 0xFF) decEnc = lenient ? Encoding.GetEncoding(1200) : Encoding.GetEncoding(1200, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);
                else if (lenient) decEnc = Encoding.GetEncoding(1201);
                start = 2;
            }
            else if (lenient)
            {
                decEnc = Encoding.GetEncoding(je.CodePage);
            }
            Decoder dec = decEnc.GetDecoder();
            const int chunk = 65536;
            char[] cbuf = new char[decEnc.GetMaxCharCount(chunk) + 16];
            int pos = start, textPos = 0, total = b.Length, tLen = text.Length;
            try
            {
                while (pos < total || (pos == total && start == total))
                {
                    int take = Math.Min(chunk, total - pos);
                    bool flush = (pos + take) >= total;
                    int got = dec.GetChars(b, pos, take, cbuf, 0, flush);
                    for (int k = 0; k < got; k++)
                    {
                        if (textPos + k >= tLen || cbuf[k] != text[textPos + k])
                        {
                            mismatchPos = textPos + k;
                            return false;
                        }
                    }
                    textPos += got;
                    pos += take;
                    if (flush) break;
                }
            }
            catch (DecoderFallbackException)
            {
                if (!lenient) VerifyStreamBytes(b, text, je, javaNorm, true, out mismatchPos);
                else mismatchPos = textPos;
                return false;
            }
            if (textPos != tLen) { mismatchPos = Math.Min(textPos, tLen); return false; }
            return true;
        }
        static bool VerifyStreamEncodeDecode(string text, string saveEncKey, Encoding je, string javaNorm, bool lenient, out int mismatchPos)
        {
            mismatchPos = -1;
            Encoding saveEnc = Codec.ForKey(saveEncKey, new EncoderReplacementFallback("?"));
            Encoder enc = saveEnc.GetEncoder();
            byte[] pre = Codec.Preamble(saveEncKey);
            const int cChunk = 32768;
            char[] inBuf = new char[cChunk];
            byte[] bBuf = new byte[pre.Length + saveEnc.GetMaxByteCount(cChunk) + 16];
            Encoding decEnc = lenient ? Encoding.GetEncoding(je.CodePage) : je;
            Decoder dec = null;
            char[] cbuf = null;
            int srcPos = 0, tLen = text.Length, textPos = 0;
            bool firstChunk = true;
            try
            {
                while (true)
                {
                    int take = Math.Min(cChunk, tLen - srcPos);
                    if (take > 1 && srcPos + take < tLen && char.IsHighSurrogate(text[srcPos + take - 1])) take--;
                    bool flush = (srcPos + take) >= tLen;
                    int bLen = 0;
                    if (firstChunk && pre.Length > 0) { Array.Copy(pre, bBuf, pre.Length); bLen = pre.Length; }
                    if (take > 0)
                    {
                        text.CopyTo(srcPos, inBuf, 0, take);
                        bLen += enc.GetBytes(inBuf, 0, take, bBuf, bLen, flush);
                    }
                    else if (flush)
                    {
                        bLen += enc.GetBytes(inBuf, 0, 0, bBuf, bLen, true);
                    }
                    int bOff = 0;
                    if (firstChunk)
                    {
                        firstChunk = false;
                        if (bLen >= 3 && bBuf[0] == 0xEF && bBuf[1] == 0xBB && bBuf[2] == 0xBF) bOff = 3;
                        if ((javaNorm == "UTF-16" || javaNorm == "UTF16") && bLen >= 2 && ((bBuf[0] == 0xFE && bBuf[1] == 0xFF) || (bBuf[0] == 0xFF && bBuf[1] == 0xFE)))
                        {
                            if (bBuf[0] == 0xFF) decEnc = lenient ? Encoding.GetEncoding(1200) : Encoding.GetEncoding(1200, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);
                            else if (lenient) decEnc = Encoding.GetEncoding(1201);
                            bOff = 2;
                        }
                        dec = decEnc.GetDecoder();
                        cbuf = new char[decEnc.GetMaxCharCount(bBuf.Length) + 16];
                    }
                    int got = dec.GetChars(bBuf, bOff, bLen - bOff, cbuf, 0, flush);
                    for (int k = 0; k < got; k++)
                    {
                        if (textPos + k >= tLen || cbuf[k] != text[textPos + k])
                        {
                            mismatchPos = textPos + k;
                            return false;
                        }
                    }
                    textPos += got;
                    srcPos += take;
                    if (flush) break;
                }
            }
            catch (DecoderFallbackException)
            {
                if (!lenient) VerifyStreamEncodeDecode(text, saveEncKey, je, javaNorm, true, out mismatchPos);
                else mismatchPos = textPos;
                return false;
            }
            if (textPos != tLen) { mismatchPos = Math.Min(textPos, tLen); return false; }
            return true;
        }

        static void CheckEncoding(CsvDoc d, Output o, Func<string, int, string, string, Issue> get)
        {
            string jn = d.S.FileEncoding ?? "";
            string jkey = Codec.SaveKeyForJava(jn);
            if (o.BadCount > 0)
            {
                Issue x = get("E_ENC_UNREP", 2, "保存する文字コード（" + Codec.EncLabel(o.EncKey) + "）で表せない文字があります",
                    "表せない文字（" + o.BadCount.ToString("N0") + " 文字）は ? に置き換わります。");
                if (jkey == "UTF-8" && o.EncKey != "UTF-8" && o.EncKey != "UTF-8-BOM") { x.FixCode = "SET_ENC_UTF8"; x.FixText = "UTF-8 で保存する（JMeter の文字コード設定と同じ）"; x.FixDefault = true; }
                else x.Detail += "JMX の文字コード（fileEncoding）を UTF-8 にして、UTF-8 で保存してください。";
                foreach (int p in o.BadChars) { int r = o.RecAtChar(p); if (r >= 0) x.Add(r, FieldAt(d, r, p - o.RecStart[r]), o.RecLine[r], null); }
                x.Count = o.BadCount;
            }
            if (jn.Trim().Length == 0)
            {
                get("W_ENC_BLANK", 1, "CSV Data Set の文字コードが空欄です",
                    "JMeter は実行する環境の既定の文字コード（Linux は通常 UTF-8、Windows の Java 17 は MS932）で読むため、環境によって文字化けします。JMX の文字コード（fileEncoding）に UTF-8 を指定してください。").Count++;
                return;
            }
            Encoding je = Codec.JavaCharset(jn);
            if (je == null)
            {
                get("W_ENC_UNKNOWN", 1, "文字コード「" + jn + "」を確かめられません", "この文字コードでは、文字化けしないかを確かめられません。").Count++;
                return;
            }
            string u = jn.Trim().ToUpperInvariant().Replace('_', '-');
            bool roundtripOk;
            int pos = -1;
            if (o.BadCount == 0 && je.CodePage == 65001 && (o.EncKey == "UTF-8" || o.EncKey == "UTF-8-BOM"))
            {
                roundtripOk = true;
            }
            else if (o.Bytes != null)
            {
                roundtripOk = VerifyStreamBytes(o.Bytes, o.Text, je, u, false, out pos);
            }
            else
            {
                roundtripOk = VerifyStreamEncodeDecode(o.Text, o.EncKey, je, u, false, out pos);
            }
            if (!roundtripOk)
            {
                if (pos < 0) pos = 0;
                Issue x = get("E_ENC_MISMATCH", 2, "JMeter が読むと文字化けします（ファイル: " + Codec.EncLabel(o.EncKey) + " / JMeter: " + jn + "）",
                    "CSV Data Set の文字コード（" + jn + "）と、保存するファイルの文字コード（" + Codec.EncLabel(o.EncKey) + "）が合っていません。");
                if (jkey != null && !string.Equals(jkey, o.EncKey, StringComparison.Ordinal))
                {
                    int dummy;
                    Codec.CheckEncodable(o.Text, jkey, new List<int>(), out dummy);
                    if (dummy == 0)
                    {
                        Encoding tje = Codec.JavaCharset(jn);
                        int dummyPos;
                        bool fixOk = (tje.CodePage == 65001 && (jkey == "UTF-8" || jkey == "UTF-8-BOM"))
                            || VerifyStreamEncodeDecode(o.Text, jkey, tje, u, false, out dummyPos);
                        if (fixOk)
                        {
                            x.FixCode = "SET_ENC_JMETER"; x.FixText = Codec.EncLabel(jkey) + " で保存する（JMeter の文字コード設定に合わせる）"; x.FixDefault = true;
                        }
                    }
                }
                if (x.FixCode == null)
                {
                    if (u == "UTF-16LE" || u == "UTF-16BE")
                        x.Detail += "Java の " + jn + " は BOM を除かずに読むため、BOM 付き UTF-16 では先頭に BOM が混入します。JMX の文字コード（fileEncoding）を UTF-16 または UTF-8 にして保存してください。";
                    else
                        x.Detail += "JMX の文字コード（fileEncoding）を UTF-8 にして、UTF-8 で保存してください。";
                }
                int r = o.RecAtChar(pos);
                if (r >= 0) x.Add(r, FieldAt(d, r, pos - o.RecStart[r]), o.RecLine[r], null); else x.Count++;
            }
            if (Codec.IsJavaShiftJis(jn)) CheckJavaShiftJis(d, o, get, jn);
        }
        // Java の Shift_JIS は、Windows の CP932（MS932）の一部の文字（～ ∥ － ￠ ￡ ￢、① ㈱ などの機種依存文字）を正しく読めない
        static void CheckJavaShiftJis(CsvDoc d, Output o, Func<string, int, string, string, Issue> get, string jn)
        {
            string t = o.Text;
            Encoding cp = Encoding.GetEncoding(932);
            char[] c1 = new char[1];
            byte[] b4 = new byte[4];
            Issue x = null;
            int len = t.Length;
            for (int p = 0; p < len; p++)
            {
                char ch = t[p];
                if (ch < 0x80) continue;
                bool bad = ch == '～' || ch == '∥' || ch == '－' || ch == '￠' || ch == '￡' || ch == '￢';
                if (!bad)
                {
                    c1[0] = ch;
                    int n = cp.GetBytes(c1, 0, 1, b4, 0);
                    if (n == 2 && (b4[0] == 0x87 || b4[0] == 0xED || b4[0] == 0xEE || b4[0] >= 0xFA)) bad = true;
                }
                if (!bad) continue;
                if (x == null) x = get("W_SJIS_JAVA", 1, "「" + jn + "」では正しく読めない文字があります",
                    "Java の Shift_JIS は、Windows の Shift_JIS（MS932）の「～ ∥ － ￠ ￡ ￢」や「① ㈱ Ⅰ」などの機種依存文字を正しく読めません。JMX の文字コードを MS932（Windows-31J）か UTF-8 にしてください。");
                int r = o.RecAtChar(p);
                if (r >= 0) x.Add(r, FieldAt(d, r, p - o.RecStart[r]), o.RecLine[r], "「" + ch + "」");
                if (x.Count > 200) break;
            }
        }
        // 1 件の中の文字の位置 → 列（近似: 表示している値の長さから求める）
        static int FieldAt(CsvDoc d, int rec, int offset)
        {
            Rec r = d.Recs[rec];
            string body = d.Body(r);
            if (offset < 0 || offset > body.Length) return -1;
            if (!d.S.Quoted)
            {
                int c = 0, p = 0;
                string dl = d.S.DelimText;
                while (true) { int k = body.IndexOf(dl, p, StringComparison.Ordinal); if (k < 0 || k >= offset) return c; c++; p = k + dl.Length; }
            }
            int col = 0; bool q = false;
            for (int i = 0; i < offset && i < body.Length; i++)
            {
                char ch = body[i];
                if (ch == '"') q = !q;
                else if (ch == d.S.DelimChar && !q) col++;
            }
            return col;
        }
    }

    // ------------------------------------------------------------------ 読み込み（別スレッド。進み具合は Percent）
    public sealed class LoadJob
    {
        public string Path;
        public string Text;          // 指定した場合はファイルを読まずに、この文字列を解析する
        public string EncKey;        // Text を指定した場合の文字コード
        public ReadSettings S;
        public volatile int Percent;
        public volatile bool Done;
        public volatile bool Cancel;
        public string Error;
        public CsvDoc Result;
        public long FileSize;
        public DateTime FileTime;

        public void Start()
        {
            Thread t = new Thread(Run);
            t.IsBackground = true;
            t.Start();
        }
        public void RunSync() { Run(); }
        void Run()
        {
            try
            {
                CsvDoc d = new CsvDoc();
                d.S = S.Clone();
                string text = Text;
                if (text == null)
                {
                    byte[] b;
                    using (FileStream fs = new FileStream(Path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                    {
                        long len = fs.Length;
                        if (len > 256L * 1024 * 1024) throw new IOException("ファイルが大きすぎます（" + (len / 1024 / 1024) + " MB）。256 MB 以下のファイルを開いてください（ファイルを分けてください）。");
                        b = new byte[len];
                        int off = 0;
                        while (off < len)
                        {
                            if (Cancel) return;
                            int k = fs.Read(b, off, (int)Math.Min(1 << 20, len - off));
                            if (k <= 0) break;
                            off += k;
                            Percent = (int)(off * 25L / Math.Max(1, len));
                        }
                        if (off < len) Array.Resize(ref b, off);
                    }
                    if (Cancel) return;
                    FileInfo fi = new FileInfo(Path);
                    FileSize = fi.Length; FileTime = fi.LastWriteTimeUtc;
                    DecodedText dt = Codec.Decode(b, S.FileEncoding);
                    b = null;
                    d.EncKey = dt.EncKey; d.DecodeWarning = dt.Warning;
                    text = dt.Text;
                }
                else d.EncKey = EncKey ?? "UTF-8";
                if (Cancel) return;
                Percent = 30;
                d.Load(text, p => { Percent = 30 + p * 70 / 100; }, () => Cancel);
                if (Cancel) return;
                d.Path = Path;
                Result = d;
            }
            catch (Exception ex) { Error = ex.Message; }
            finally { Percent = 100; Done = true; }
        }
    }

    // ------------------------------------------------------------------ 書き出し＋JMeter チェック（別スレッド。進み具合は Percent）
    public sealed class CheckJob
    {
        public CsvDoc Doc;
        public bool BuildBytes;
        public volatile int Percent;
        public volatile bool Done;
        public volatile bool Cancel;
        public string Error;
        public Output Out;
        public CheckResult Result;

        public void Start()
        {
            Thread t = new Thread(Run);
            t.IsBackground = true;
            t.Start();
        }
        public void RunSync() { Run(); }
        void Run()
        {
            try
            {
                Output o = Doc.Build(BuildBytes, p => { Percent = p * 40 / 100; }, () => Cancel);
                if (Cancel || o == null) return;
                Out = o;
                Percent = 40;
                CheckResult cr = Validator.Run(Doc, o, p => { Percent = 40 + p * 60 / 100; }, () => Cancel);
                if (Cancel || cr == null) return;
                Result = cr;
            }
            catch (Exception ex) { Error = ex.Message; }
            finally { Percent = 100; Done = true; }
        }
    }

    public sealed class RecColEventArgs : EventArgs
    {
        public int Rec; public int Col;
        public RecColEventArgs(int rec, int col) { Rec = rec; Col = col; }
    }

    // ------------------------------------------------------------------ 一覧の表（仮想モード。見えている部分だけを描く）
    public class CsvGrid : DataGridView
    {
        public CsvDoc Doc;
        List<int> view;
        public readonly HashSet<Rec> Pinned = new HashSet<Rec>();
        public string FilterText = "";
        public int FilterCol = -1;
        public bool FilterCase, FilterChanged, FilterProblems;
        public Func<string, bool> Confirm;
        public Action<string> Notify;
        public event EventHandler<RecColEventArgs> EditInDetail;
        public event EventHandler DetailSyncRequested;
        public float UiScale = 1f;
        Font boldFont, smallFont;
        int lastRow = -1, lastCol = -1;
        int activeRow = -1, lastActiveRow = -1;
        int selRowCountCache = -1, firstSelRowCache = -2;
        bool syncingSelection;
        static readonly char[] Special = { '\r', '\n', '\t' };
        public const int DisplayMax = 300;
        void InvalidateSelCache() { selRowCountCache = -1; firstSelRowCache = -2; }
        public int SelectedRowCount
        {
            get
            {
                if (selRowCountCache < 0) selRowCountCache = Rows.GetRowCount(DataGridViewElementStates.Selected);
                return selRowCountCache;
            }
        }
        int FirstSelectedRow
        {
            get
            {
                if (firstSelRowCache == -2) firstSelRowCache = SelectedRowCount > 0 ? Rows.GetFirstRow(DataGridViewElementStates.Selected) : -1;
                return firstSelRowCache;
            }
        }

        public CsvGrid()
        {
            DoubleBuffered = true;
            VirtualMode = true;
            AllowUserToAddRows = false;
            AllowUserToDeleteRows = false;
            AllowUserToOrderColumns = false;
            AllowUserToResizeRows = false;
            RowHeadersWidthSizeMode = DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            SelectionMode = DataGridViewSelectionMode.RowHeaderSelect;
            MultiSelect = true;
            ClipboardCopyMode = DataGridViewClipboardCopyMode.Disable;
            EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2;
            EnableHeadersVisualStyles = false;
            BorderStyle = BorderStyle.None;
            BackgroundColor = Theme.Back;
            GridColor = Theme.GridLine;
            ShowCellToolTips = true;
            ShowCellErrors = false;
            ShowRowErrors = false;
            StandardTab = false;
            DefaultCellStyle.BackColor = Theme.Back;
            DefaultCellStyle.ForeColor = Theme.Text;
            DefaultCellStyle.SelectionBackColor = Theme.Accent;
            DefaultCellStyle.SelectionForeColor = Color.White;
            DefaultCellStyle.WrapMode = DataGridViewTriState.False;
            ColumnHeadersDefaultCellStyle.BackColor = Theme.Panel2;
            ColumnHeadersDefaultCellStyle.ForeColor = Theme.Text;
            ColumnHeadersDefaultCellStyle.SelectionBackColor = Theme.Panel2;
            RowHeadersDefaultCellStyle.BackColor = Theme.Panel;
            RowHeadersDefaultCellStyle.ForeColor = Theme.Muted;
            RowHeadersDefaultCellStyle.SelectionBackColor = Theme.Accent;
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing) { if (boldFont != null) boldFont.Dispose(); if (smallFont != null) smallFont.Dispose(); }
            base.Dispose(disposing);
        }
        protected override void OnFontChanged(EventArgs e)
        {
            base.OnFontChanged(e);
            if (boldFont != null) boldFont.Dispose();
            if (smallFont != null) smallFont.Dispose();
            boldFont = new Font(Font, FontStyle.Bold);
            smallFont = new Font(Font.FontFamily, Math.Max(6f, Font.SizeInPoints - 1.5f));
            RowTemplate.Height = Font.Height + (int)(8 * UiScale);
            ColumnHeadersHeight = Font.Height * 2 + (int)(10 * UiScale);
        }

        // ---------------------------------------------------------- 文書との対応
        public void Attach(CsvDoc d)
        {
            if (!object.ReferenceEquals(Doc, d))
            {
                if (Doc != null) Doc.Changed -= OnDocChanged;
                Doc = d;
                if (d != null) d.Changed += OnDocChanged;
            }
            view = null;
            Pinned.Clear();
            activeRow = -1; lastActiveRow = -1; lastRow = -1; lastCol = -1;
            InvalidateSelCache();
            FilterText = ""; FilterCol = -1; FilterChanged = false; FilterProblems = false;
            RebuildColumns();
        }
        void OnDocChanged(object sender, DocChange e)
        {
            if (e.Structural) { if (view != null) Reapply(); else SyncRowCount(); }
            EnsureColumns();
            Invalidate();
        }
        public bool IsFiltered { get { return view != null; } }
        public bool IsSyncingSelection { get { return syncingSelection; } }
        public int ViewCount { get { if (Doc == null) return 0; return view != null ? view.Count : Math.Max(0, Doc.DataCount); } }
        public int RecAt(int row)
        {
            if (Doc == null || row < 0) return -1;
            if (view != null) return row < view.Count ? view[row] : -1;
            int r = row + Doc.HeaderOffset;
            return r < Doc.Recs.Count ? r : -1;
        }
        public int RowOf(int rec)
        {
            if (Doc == null || rec < 0) return -1;
            if (view == null) { int r = rec - Doc.HeaderOffset; return (r >= 0 && r < Doc.DataCount) ? r : -1; }
            int k = view.BinarySearch(rec);
            return k >= 0 ? k : -1;
        }
        public int CurrentRec { get { return CurrentCell == null ? -1 : RecAt(CurrentCell.RowIndex); } }
        public int CurrentCol { get { return CurrentCell == null ? -1 : CurrentCell.ColumnIndex; } }
        public int ActiveRowIndex
        {
            get
            {
                if (Doc == null || RowCount == 0) return -1;
                int selRowCount = SelectedRowCount;
                if (selRowCount > 0)
                {
                    if (activeRow >= 0 && activeRow < RowCount && (Rows.GetRowState(activeRow) & DataGridViewElementStates.Selected) != 0)
                        return activeRow;
                    if (CurrentCell != null && CurrentCell.RowIndex >= 0 && CurrentCell.RowIndex < RowCount
                        && (Rows.GetRowState(CurrentCell.RowIndex) & DataGridViewElementStates.Selected) != 0)
                        return CurrentCell.RowIndex;
                    int firstSel = FirstSelectedRow;
                    if (firstSel >= 0 && firstSel < RowCount) return firstSel;
                }
                if (CurrentCell != null && CurrentCell.RowIndex >= 0 && CurrentCell.RowIndex < RowCount)
                    return CurrentCell.RowIndex;
                if (SelectedCells.Count > 0)
                {
                    int r = SelectedCells[0].RowIndex;
                    if (r >= 0 && r < RowCount) return r;
                }
                return -1;
            }
        }
        public int ActiveRec { get { int r = ActiveRowIndex; return r < 0 ? -1 : RecAt(r); } }

        public void ApplyFilter()
        {
            activeRow = -1; lastActiveRow = -1;
            bool any = !string.IsNullOrEmpty(FilterText) || FilterChanged || FilterProblems;
            if (!any) { view = null; Pinned.Clear(); }
            else view = Doc.Filter(FilterText, FilterCol, FilterCase, FilterChanged, FilterProblems, Pinned);
            SyncRowCount();
        }
        void Reapply()
        {
            activeRow = -1; lastActiveRow = -1;
            view = Doc.Filter(FilterText, FilterCol, FilterCase, FilterChanged, FilterProblems, Pinned);
            SyncRowCount();
        }
        public void SyncRowCount()
        {
            int n = ViewCount;
            int cur = RowCount;
            if (cur != n)
            {
                InvalidateSelCache();
                if (n == 0 || (cur - n) > 500)
                {
                    // WinForms の DataGridView は RowCount を大きく縮小すると 1 行ずつ RemoveAt して極端に遅いため一括クリアする
                    bool prev = syncingSelection;
                    syncingSelection = true;
                    try
                    {
                        if (IsCurrentCellInEditMode) CancelEdit();
                        ClearSelection();
                        Rows.Clear();
                        if (n > 0) RowCount = n;
                    }
                    finally { syncingSelection = prev; }
                }
                else
                {
                    RowCount = n;
                }
            }
            if (activeRow >= RowCount) activeRow = -1;
            InvalidateSelCache();
            UpdateRowHeaderWidth();
            Invalidate();
        }
        void UpdateRowHeaderWidth()
        {
            if (Doc == null) return;
            int digits = Math.Max(3, Math.Max(1, Doc.DataCount).ToString("N0").Length);
            int w = TextRenderer.MeasureText(new string('0', digits), Font).Width + (int)(22 * UiScale);
            if (Math.Abs(RowHeadersWidth - w) > 2) RowHeadersWidth = w;
        }
        public void RebuildColumns()
        {
            InvalidateSelCache();
            if (RowCount > 0)
            {
                bool prev = syncingSelection;
                syncingSelection = true;
                try
                {
                    if (IsCurrentCellInEditMode) CancelEdit();
                    ClearSelection();
                    Rows.Clear();
                }
                finally { syncingSelection = prev; }
            }
            Columns.Clear();
            if (Doc == null) return;
            int n = Math.Max(1, Math.Max(Doc.ColumnCount, Doc.VarNames.Length));
            int unit = Math.Max(5, TextRenderer.MeasureText("0000000000", Font).Width / 10);
            int[] w = Doc.SuggestWidths(n, unit, (int)(64 * UiScale), (int)(320 * UiScale), (int)(18 * UiScale));
            DataGridViewColumn[] cols = new DataGridViewColumn[n];
            for (int k = 0; k < n; k++) cols[k] = NewColumn(k, w[k]);
            Columns.AddRange(cols);
            RowCount = ViewCount;
            InvalidateSelCache();
            UpdateRowHeaderWidth();
        }
        DataGridViewColumn NewColumn(int k, int width)
        {
            DataGridViewTextBoxColumn c = new DataGridViewTextBoxColumn();
            c.FillWeight = 1;
            c.SortMode = DataGridViewColumnSortMode.NotSortable;
            c.Width = width;
            c.MinimumWidth = (int)(28 * UiScale);
            c.MaxInputLength = 1 << 20;
            c.HeaderText = HeaderName(k);
            return c;
        }
        public string HeaderName(int k)
        {
            string[] names = Doc == null ? new string[0] : Doc.VarNames;
            if (k < names.Length) return names[k].Length == 0 ? "（空の変数名）" : names[k];
            return names.Length == 0 ? "列" + (k + 1) : "（変数なし）";
        }
        public void EnsureColumns()
        {
            if (Doc == null) return;
            int n = Math.Max(1, Math.Max(Doc.ColumnCount, Doc.VarNames.Length));
            if (ColumnCount < n)
            {
                int unit = Math.Max(5, TextRenderer.MeasureText("0000000000", Font).Width / 10);
                List<DataGridViewColumn> add = new List<DataGridViewColumn>();
                for (int k = ColumnCount; k < n; k++) add.Add(NewColumn(k, (int)(110 * UiScale)));
                Columns.AddRange(add.ToArray());
            }
            else if (ColumnCount > n)
            {
                if (CurrentCell != null && CurrentCell.ColumnIndex >= n && RowCount > 0) CurrentCell = this[n - 1, CurrentCell.RowIndex];
                while (ColumnCount > n) Columns.RemoveAt(ColumnCount - 1);
            }
            for (int k = 0; k < ColumnCount; k++) { string h = HeaderName(k); if (Columns[k].HeaderText != h) Columns[k].HeaderText = h; }
        }
        public void AutoWidths()
        {
            if (Doc == null) return;
            int n = ColumnCount;
            int unit = Math.Max(5, TextRenderer.MeasureText("0000000000", Font).Width / 10);
            int[] w = Doc.SuggestWidths(n, unit, (int)(64 * UiScale), (int)(320 * UiScale), (int)(18 * UiScale));
            for (int k = 0; k < n; k++) Columns[k].Width = w[k];
        }

        // ---------------------------------------------------------- 値・表示
        protected override void OnCellValueNeeded(DataGridViewCellValueEventArgs e)
        {
            base.OnCellValueNeeded(e);
            int rec = RecAt(e.RowIndex);
            if (rec < 0) return;
            e.Value = Doc.Recs[rec].Get(e.ColumnIndex);
        }
        protected override void OnCellValuePushed(DataGridViewCellValueEventArgs e)
        {
            base.OnCellValuePushed(e);
            int rec = RecAt(e.RowIndex);
            if (rec < 0) return;
            string v = (e.Value == null || e.Value is DBNull) ? "" : e.Value.ToString();
            Doc.SetCell(rec, e.ColumnIndex, v);
        }
        public static string Display(string v)
        {
            if (v == null) return "";
            string s = v.Length > DisplayMax ? v.Substring(0, DisplayMax) : v;
            if (s.IndexOfAny(Special) >= 0) s = s.Replace("\r\n", "↵").Replace('\r', '↵').Replace('\n', '↵').Replace('\t', '→');
            if (v.Length > DisplayMax) s += " …";
            return s;
        }
        protected override void OnCellFormatting(DataGridViewCellFormattingEventArgs e)
        {
            base.OnCellFormatting(e);
            if (Doc == null || e.RowIndex < 0 || e.ColumnIndex < 0) return;
            int rec = RecAt(e.RowIndex);
            if (rec < 0) return;
            Rec r = Doc.Recs[rec];
            int c = e.ColumnIndex;
            string v = r.Get(c);
            if (v != null && (v.Length > DisplayMax || v.IndexOfAny(Special) >= 0))
            {
                e.Value = Display(v);
                e.FormattingApplied = true;
            }
            if (v != null && Doc.HasSpecial(v)) e.CellStyle.ForeColor = Theme.Warn;
            else
            {
                string[] names = Doc.VarNames;
                if (names.Length > 0 && c >= names.Length) e.CellStyle.ForeColor = Theme.Muted;
            }
            if (v != null && r.CellChanged(c)) e.CellStyle.BackColor = Theme.Changed;
            else if ((e.RowIndex & 1) == 1) e.CellStyle.BackColor = Theme.AltRow;
        }
        protected override void OnCellToolTipTextNeeded(DataGridViewCellToolTipTextNeededEventArgs e)
        {
            base.OnCellToolTipTextNeeded(e);
            if (Doc == null) return;
            if (e.RowIndex < 0 && e.ColumnIndex >= 0)
            {
                string[] names = Doc.VarNames;
                e.ToolTipText = (e.ColumnIndex + 1) + " 列目: " + HeaderName(e.ColumnIndex) + (e.ColumnIndex >= names.Length && names.Length > 0 ? "\r\n変数名が無い列です。JMeter はこの列を読みません。" : "");
                return;
            }
            int rec = RecAt(e.RowIndex);
            if (rec < 0) return;
            Rec r = Doc.Recs[rec];
            if (e.ColumnIndex < 0)
            {
                string t = "データ " + (rec - Doc.HeaderOffset + 1).ToString("N0") + " 行目" + (r.Line > 0 && r.Orig != null ? "（元のファイルの " + r.Line.ToString("N0") + " 行目）" : "（新しい行）");
                string p = Doc.RowProblemText(r);
                if (p.Length > 0) t += "\r\n" + p;
                e.ToolTipText = t;
                return;
            }
            string v = r.Get(e.ColumnIndex);
            if (v == null) { e.ToolTipText = "この行には、この列がありません（JMeter は前の行の値のままにします）"; return; }
            if (v.Length > 40 || v.IndexOfAny(Special) >= 0) e.ToolTipText = v.Length > 1500 ? v.Substring(0, 1500) + " …" : v;
        }
        protected override void OnCellPainting(DataGridViewCellPaintingEventArgs e)
        {
            base.OnCellPainting(e);
            if (e.Handled || Doc == null) return;
            if (e.RowIndex == -1) { PaintColumnHeader(e); return; }
            if (e.ColumnIndex == -1) { PaintRowHeader(e); return; }
            int rec = RecAt(e.RowIndex);
            if (rec < 0) return;
            Rec r = Doc.Recs[rec];
            bool selected = (e.State & DataGridViewElementStates.Selected) != 0;
            if (e.ColumnIndex >= r.F.Length)
            {
                e.Paint(e.ClipBounds, DataGridViewPaintParts.Background | DataGridViewPaintParts.Border | DataGridViewPaintParts.Focus);
                if (!selected)
                {
                    Rectangle b = e.CellBounds;
                    b.Width -= 1; b.Height -= 1;
                    using (HatchBrush hb = new HatchBrush(HatchStyle.BackwardDiagonal, Theme.MissingLine, Theme.Missing)) e.Graphics.FillRectangle(hb, b);
                }
                e.Handled = true;
                return;
            }
            if (r.CellChanged(e.ColumnIndex))
            {
                e.Paint(e.ClipBounds, DataGridViewPaintParts.All);
                int s = (int)(6 * UiScale);
                Point p0 = new Point(e.CellBounds.Left, e.CellBounds.Top);
                using (SolidBrush br = new SolidBrush(selected ? Color.White : Theme.Accent))
                    e.Graphics.FillPolygon(br, new Point[] { p0, new Point(p0.X + s, p0.Y), new Point(p0.X, p0.Y + s) });
                e.Handled = true;
            }
        }
        void PaintColumnHeader(DataGridViewCellPaintingEventArgs e)
        {
            Graphics g = e.Graphics;
            Rectangle b = e.CellBounds;
            int k = e.ColumnIndex;
            bool cur = CurrentCell != null && CurrentCell.ColumnIndex == k;
            using (SolidBrush bg = new SolidBrush(cur && k >= 0 ? Theme.AccentSoft : Theme.Panel2)) g.FillRectangle(bg, b);
            using (Pen line = new Pen(Theme.Border)) g.DrawLine(line, b.Right - 1, b.Top, b.Right - 1, b.Bottom - 1);
            using (SolidBrush ac = new SolidBrush(Theme.Accent)) g.FillRectangle(ac, b.Left, b.Bottom - (int)(2 * UiScale), b.Width, (int)(2 * UiScale));
            int pad = (int)(6 * UiScale);
            if (k < 0)
            {
                TextRenderer.DrawText(g, "行", smallFont, new Rectangle(b.Left, b.Top, b.Width - pad, b.Height), Theme.Muted, TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
                e.Handled = true;
                return;
            }
            string[] names = Doc.VarNames;
            string name = HeaderName(k);
            Color fc = Theme.Accent;
            if (k >= names.Length || names[k].Length == 0) fc = Theme.Warn;
            int h1 = smallFont.Height;
            TextRenderer.DrawText(g, (k + 1).ToString(), smallFont, new Rectangle(b.Left + pad, b.Top + (int)(3 * UiScale), b.Width - pad * 2, h1), Theme.Muted, TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            TextRenderer.DrawText(g, name, boldFont, new Rectangle(b.Left + pad, b.Top + (int)(3 * UiScale) + h1, b.Width - pad * 2, b.Height - h1 - (int)(5 * UiScale)), fc, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            e.Handled = true;
        }
        void PaintRowHeader(DataGridViewCellPaintingEventArgs e)
        {
            int rec = RecAt(e.RowIndex);
            if (rec < 0) return;
            Rec r = Doc.Recs[rec];
            Graphics g = e.Graphics;
            Rectangle b = e.CellBounds;
            bool sel = (e.State & DataGridViewElementStates.Selected) != 0;
            bool cur = e.RowIndex == ActiveRowIndex;
            Color back = sel ? Theme.Accent : (cur ? Theme.AccentSoft : Theme.Panel);
            using (SolidBrush bg = new SolidBrush(back)) g.FillRectangle(bg, b);
            using (Pen line = new Pen(Theme.Border))
            {
                g.DrawLine(line, b.Right - 1, b.Top, b.Right - 1, b.Bottom - 1);
                g.DrawLine(line, b.Left, b.Bottom - 1, b.Right - 1, b.Bottom - 1);
            }
            if (r.Changed)
                using (SolidBrush mk = new SolidBrush(sel ? Color.White : Theme.Accent)) g.FillRectangle(mk, b.Left, b.Top + 1, (int)(3 * UiScale), b.Height - 2);
            int prob = Doc.RowProblem(r);
            string num = (rec - Doc.HeaderOffset + 1).ToString("N0");
            Color fc = sel ? Color.White : (prob > 0 ? Theme.Warn : Theme.Muted);
            int pad = (int)(6 * UiScale);
            Font f = (prob > 0 || cur) ? boldFont : Font;
            TextRenderer.DrawText(g, num, f, new Rectangle(b.Left, b.Top, b.Width - pad, b.Height), fc, TextFormatFlags.Right | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            if (prob > 0) TextRenderer.DrawText(g, "!", boldFont, new Rectangle(b.Left + (int)(5 * UiScale), b.Top, b.Width, b.Height), fc, TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            e.Handled = true;
        }
        void RefreshActiveRowHeader()
        {
            int r = ActiveRowIndex;
            if (lastActiveRow != r)
            {
                if (lastActiveRow >= 0 && lastActiveRow < RowCount) InvalidateCell(-1, lastActiveRow);
                if (r >= 0 && r < RowCount) InvalidateCell(-1, r);
                lastActiveRow = r;
            }
        }
        void RaiseDetailSync()
        {
            if (syncingSelection) return;
            EventHandler h = DetailSyncRequested;
            if (h != null) h(this, EventArgs.Empty);
        }
        protected override void OnCurrentCellChanged(EventArgs e)
        {
            if (CurrentCell != null) activeRow = CurrentCell.RowIndex;
            base.OnCurrentCellChanged(e);
            int row = CurrentCell == null ? -1 : CurrentCell.RowIndex;
            int col = CurrentCell == null ? -1 : CurrentCell.ColumnIndex;
            if (lastRow >= 0 && lastRow < RowCount) InvalidateCell(-1, lastRow);
            if (row >= 0) InvalidateCell(-1, row);
            if (lastCol != col)
            {
                if (lastCol >= 0 && lastCol < ColumnCount) InvalidateCell(lastCol, -1);
                if (col >= 0) InvalidateCell(col, -1);
            }
            lastRow = row; lastCol = col;
            RefreshActiveRowHeader();
        }
        protected override void OnSelectionChanged(EventArgs e)
        {
            InvalidateSelCache();
            base.OnSelectionChanged(e);
            RefreshActiveRowHeader();
        }
        protected override void OnMouseDown(MouseEventArgs e)
        {
            HitTestInfo hit = Doc != null ? HitTest(e.X, e.Y) : HitTestInfo.Nowhere;
            bool isRowHeader = (hit.Type == DataGridViewHitTestType.RowHeader && hit.RowIndex >= 0 && hit.RowIndex < RowCount);
            bool isCell = (hit.Type == DataGridViewHitTestType.Cell && hit.RowIndex >= 0 && hit.RowIndex < RowCount && hit.ColumnIndex >= 0 && hit.ColumnIndex < ColumnCount);
            if (isRowHeader && e.Button == MouseButtons.Left)
            {
                bool shift = (ModifierKeys & Keys.Shift) != 0;
                bool ctrl = (ModifierKeys & Keys.Control) != 0;
                activeRow = hit.RowIndex;
                MouseEventArgs pass = e;
                if (!shift && !ctrl)
                {
                    if (IsCurrentCellInEditMode) EndEdit();
                    int col = (CurrentCell != null && CurrentCell.ColumnIndex >= 0 && CurrentCell.ColumnIndex < ColumnCount) ? CurrentCell.ColumnIndex : 0;
                    if (ColumnCount > 0)
                    {
                        int prevFirst = FirstDisplayedScrollingRowIndex;
                        syncingSelection = true;
                        try
                        {
                            try { CurrentCell = this[col, hit.RowIndex]; } catch (InvalidOperationException) { }
                        }
                        finally { syncingSelection = false; }
                        if (FirstDisplayedScrollingRowIndex != prevFirst)
                        {
                            Rectangle rc = GetRowDisplayRectangle(hit.RowIndex, false);
                            if (rc.Height > 0) pass = new MouseEventArgs(e.Button, e.Clicks, e.X, rc.Top + rc.Height / 2, e.Delta);
                        }
                    }
                }
                base.OnMouseDown(pass);
                RefreshActiveRowHeader();
                RaiseDetailSync();
                return;
            }
            if (isRowHeader && e.Button == MouseButtons.Right)
            {
                activeRow = hit.RowIndex;
                bool sel = (Rows.GetRowState(hit.RowIndex) & DataGridViewElementStates.Selected) != 0;
                if (!sel)
                {
                    if (IsCurrentCellInEditMode) EndEdit();
                    int col = (CurrentCell != null && CurrentCell.ColumnIndex >= 0 && CurrentCell.ColumnIndex < ColumnCount) ? CurrentCell.ColumnIndex : 0;
                    syncingSelection = true;
                    try
                    {
                        ClearSelection();
                        if (ColumnCount > 0)
                        {
                            try { CurrentCell = this[col, hit.RowIndex]; } catch (InvalidOperationException) { }
                        }
                        Rows[hit.RowIndex].Selected = true;
                    }
                    finally { syncingSelection = false; }
                }
                base.OnMouseDown(e);
                RefreshActiveRowHeader();
                RaiseDetailSync();
                return;
            }
            if (isCell)
            {
                activeRow = hit.RowIndex;
                base.OnMouseDown(e);
                RefreshActiveRowHeader();
                RaiseDetailSync();
                return;
            }
            base.OnMouseDown(e);
        }
        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (Doc != null && (e.Button & MouseButtons.Left) != 0)
            {
                HitTestInfo hit = HitTest(e.X, e.Y);
                if (hit.Type == DataGridViewHitTestType.RowHeader && hit.RowIndex >= 0 && hit.RowIndex < RowCount && activeRow != hit.RowIndex)
                {
                    activeRow = hit.RowIndex;
                    if ((Rows.GetRowState(hit.RowIndex) & DataGridViewElementStates.Selected) != 0)
                    {
                        RefreshActiveRowHeader();
                        RaiseDetailSync();
                    }
                }
            }
        }

        // ---------------------------------------------------------- 編集の開始（改行・タブを含む値・長い値は詳細で編集）
        public static bool NeedsDetail(string v) { return v != null && (v.Length > DisplayMax || v.IndexOfAny(Special) >= 0); }
        protected override void OnCellBeginEdit(DataGridViewCellCancelEventArgs e)
        {
            base.OnCellBeginEdit(e);
            if (e.Cancel) return;
            if (Doc == null || Doc.ReadOnly) { e.Cancel = true; if (Doc != null && Notify != null) Notify("読み取り専用です（表示 → 読み取り専用 を外すと編集できます）"); return; }
            int rec = RecAt(e.RowIndex);
            if (rec < 0) { e.Cancel = true; return; }
            string v = Doc.Recs[rec].Get(e.ColumnIndex);
            if (NeedsDetail(v))
            {
                e.Cancel = true;
                EventHandler<RecColEventArgs> h = EditInDetail;
                if (h != null) h(this, new RecColEventArgs(rec, e.ColumnIndex));
            }
        }
        protected override void OnEditingControlShowing(DataGridViewEditingControlShowingEventArgs e)
        {
            base.OnEditingControlShowing(e);
            TextBox tb = e.Control as TextBox;
            if (tb == null || CurrentCell == null) return;
            int rec = RecAt(CurrentCell.RowIndex);
            if (rec < 0) return;
            string v = Doc.Recs[rec].Get(CurrentCell.ColumnIndex);
            if (v != null && tb.Text != v && !NeedsDetail(v)) tb.Text = v;
        }

        // ---------------------------------------------------------- キー操作
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (!IsCurrentCellInEditMode && Doc != null)
            {
                switch (keyData)
                {
                    case Keys.Control | Keys.C: CopySelection(false); return true;
                    case Keys.Control | Keys.X: CopySelection(true); return true;
                    case Keys.Control | Keys.V: PasteClipboard(); return true;
                    case Keys.Delete: ClearSelectedValues(); return true;
                    case Keys.Control | Keys.Z: UndoAction(); return true;
                    case Keys.Control | Keys.Y: RedoAction(); return true;
                    case Keys.Control | Keys.Shift | Keys.Z: RedoAction(); return true;
                    case Keys.Control | Keys.A: SelectAll(); return true;
                    case Keys.Control | Keys.Enter: RequestDetail(); return true;
                }
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }
        // 選んでいるセルを、詳細の編集欄で編集する
        public void RequestDetail()
        {
            if (Doc == null) return;
            int rec = ActiveRec;
            if (rec < 0) return;
            int col = CurrentCol >= 0 ? CurrentCol : 0;
            EventHandler<RecColEventArgs> h = EditInDetail;
            if (h != null) h(this, new RecColEventArgs(rec, col));
        }
        public void UndoAction()
        {
            if (IsCurrentCellInEditMode) EndEdit();
            string lbl = Doc != null ? Doc.UndoLabel : "";
            int[] f = Doc.Undo();
            if (f == null) { if (Notify != null) Notify("元に戻す操作はありません"); return; }
            GoTo(f[0], f[1]);
            RaiseDetailSync();
            if (Notify != null) Notify(string.IsNullOrEmpty(lbl) ? "元に戻しました" : ("元に戻しました: " + lbl));
        }
        public void RedoAction()
        {
            if (IsCurrentCellInEditMode) EndEdit();
            string lbl = Doc != null ? Doc.RedoLabel : "";
            int[] f = Doc.Redo();
            if (f == null) { if (Notify != null) Notify("やり直す操作はありません"); return; }
            GoTo(f[0], f[1]);
            RaiseDetailSync();
            if (Notify != null) Notify(string.IsNullOrEmpty(lbl) ? "やり直しました" : ("やり直しました: " + lbl));
        }
        public List<int> VisibleRecs()
        {
            if (Doc == null) return new List<int>();
            if (view != null) return new List<int>(view);
            return Doc.AllDataRecs();
        }
        public void PinRange(int startRec, int count)
        {
            if (Doc == null || view == null || count <= 0) return;
            int end = Math.Min(Doc.Recs.Count, startRec + count);
            for (int i = Math.Max(0, startRec); i < end; i++) Pinned.Add(Doc.Recs[i]);
            Reapply();
        }
        public bool GoTo(int rec, int col)
        {
            if (Doc == null || Doc.DataCount == 0) return false;
            if (rec < Doc.HeaderOffset) rec = Doc.HeaderOffset;
            if (rec >= Doc.Recs.Count) rec = Doc.Recs.Count - 1;
            int row = RowOf(rec);
            if (row < 0 && view != null)
            {
                Pinned.Add(Doc.Recs[rec]);
                Reapply();
                row = RowOf(rec);
            }
            if (row < 0 || RowCount == 0) return false;
            if (col < 0) col = CurrentCell != null ? CurrentCell.ColumnIndex : 0;
            if (col >= ColumnCount) col = ColumnCount - 1;
            activeRow = row;
            try { CurrentCell = this[col, row]; } catch (InvalidOperationException) { return false; }
            RefreshActiveRowHeader();
            return true;
        }
        public void SyncColumnFromDetail(int rec, int col)
        {
            if (Doc == null || RowCount == 0 || col < 0 || col >= ColumnCount) return;
            int row = RowOf(rec);
            if (row < 0) return;
            int selRowCount = SelectedRowCount;
            if (selRowCount > 1)
            {
                if (!Columns[col].Displayed)
                {
                    try { FirstDisplayedScrollingColumnIndex = col; } catch (InvalidOperationException) { }
                }
                return;
            }
            if (CurrentCell != null && CurrentCell.RowIndex == row && CurrentCell.ColumnIndex == col) return;
            bool singleRowSel = (selRowCount == 1 && (Rows.GetRowState(row) & DataGridViewElementStates.Selected) != 0);
            syncingSelection = true;
            try
            {
                activeRow = row;
                try { CurrentCell = this[col, row]; } catch (InvalidOperationException) { }
                if (singleRowSel && row < RowCount) Rows[row].Selected = true;
                InvalidateSelCache();
            }
            finally { syncingSelection = false; }
            RefreshActiveRowHeader();
        }

        // ---------------------------------------------------------- 選択
        public int SelectedRecCount
        {
            get
            {
                if (Doc == null || RowCount == 0) return 0;
                int selCount = SelectedRowCount;
                if (selCount > 0) return selCount;
                int sc = SelectedCells.Count;
                if (sc == 0) return CurrentCell != null ? 1 : 0;
                if (sc == 1) return 1;
                return SelectedRecs().Count;
            }
        }
        public List<int> SelectedRecs()
        {
            List<int> res = new List<int>();
            if (Doc == null) return res;
            int n = RowCount;
            int selCount = SelectedRowCount;
            if (selCount > 0)
            {
                if (selCount >= n) return VisibleRecs();
                res.Capacity = selCount;
                int first = FirstSelectedRow;
                if (first < 0) first = 0;
                int found = 0;
                for (int i = first; i < n && found < selCount; i++)
                {
                    if ((Rows.GetRowState(i) & DataGridViewElementStates.Selected) != 0)
                    {
                        res.Add(RecAt(i));
                        found++;
                    }
                }
                return res;
            }
            SortedSet<int> rows = new SortedSet<int>();
            if (SelectedCells.Count <= 200000) foreach (DataGridViewCell c in SelectedCells) rows.Add(c.RowIndex);
            if (rows.Count == 0 && CurrentCell != null) rows.Add(CurrentCell.RowIndex);
            foreach (int r in rows) res.Add(RecAt(r));
            return res;
        }
        bool SelectionRect(out int r0, out int r1, out int c0, out int c1)
        {
            r0 = int.MaxValue; r1 = -1; c0 = int.MaxValue; c1 = -1;
            if (SelectedCells.Count > 2000000) return false;
            foreach (DataGridViewCell c in SelectedCells)
            {
                if (c.RowIndex < r0) r0 = c.RowIndex; if (c.RowIndex > r1) r1 = c.RowIndex;
                if (c.ColumnIndex < c0) c0 = c.ColumnIndex; if (c.ColumnIndex > c1) c1 = c.ColumnIndex;
            }
            if (r1 < 0 && CurrentCell != null) { r0 = r1 = CurrentCell.RowIndex; c0 = c1 = CurrentCell.ColumnIndex; }
            return r1 >= 0;
        }
        public void CopySelection(bool cut)
        {
            if (Doc == null || RowCount == 0) return;
            StringBuilder sb = new StringBuilder();
            int rowsN = 0, cells = 0;
            List<Rec> cutRecs = cut && !Doc.ReadOnly ? new List<Rec>() : null;
            List<string[]> cutAfter = cut && !Doc.ReadOnly ? new List<string[]>() : null;
            int cutFocusRec = -1, cutFocusCol = -1;
            if (SelectedRowCount > 0)
            {
                int nc = ColumnCount;
                List<int> sel = SelectedRecs();
                for (int si = 0; si < sel.Count; si++)
                {
                    int rec = sel[si];
                    Rec r = Doc.Recs[rec];
                    string[] clearArr = null;
                    for (int c = 0; c < nc; c++)
                    {
                        if (c > 0) sb.Append('\t');
                        string v = r.Get(c);
                        sb.Append(Codec.ClipboardField(v));
                        cells++;
                        if (cutRecs != null && c < r.F.Length && r.F[c].Length > 0)
                        {
                            if (clearArr == null) clearArr = (string[])r.F.Clone();
                            clearArr[c] = "";
                            if (cutFocusRec < 0) { cutFocusRec = rec; cutFocusCol = c; }
                        }
                    }
                    if (clearArr != null) { cutRecs.Add(r); cutAfter.Add(clearArr); }
                    sb.Append("\r\n"); rowsN++;
                }
            }
            else
            {
                int r0, r1, c0, c1;
                if (!SelectionRect(out r0, out r1, out c0, out c1)) return;
                bool hasCellSel = SelectedCells.Count > 0;
                for (int row = r0; row <= r1; row++)
                {
                    int rec = RecAt(row);
                    Rec r = Doc.Recs[rec];
                    string[] clearArr = null;
                    for (int c = c0; c <= c1; c++)
                    {
                        if (c > c0) sb.Append('\t');
                        bool sel = !hasCellSel || this[c, row].Selected;
                        sb.Append(sel ? Codec.ClipboardField(r.Get(c)) : "");
                        cells++;
                        if (cutRecs != null && sel && c < r.F.Length && r.F[c].Length > 0)
                        {
                            if (clearArr == null) clearArr = (string[])r.F.Clone();
                            clearArr[c] = "";
                            if (cutFocusRec < 0) { cutFocusRec = rec; cutFocusCol = c; }
                        }
                    }
                    if (clearArr != null) { cutRecs.Add(r); cutAfter.Add(clearArr); }
                    sb.Append("\r\n"); rowsN++;
                }
            }
            if (sb.Length == 0) return;
            try { Clipboard.SetText(sb.ToString()); }
            catch (ExternalException) { if (Notify != null) Notify("クリップボードを使えませんでした。もう一度試してください"); return; }
            if (cutRecs != null && cutRecs.Count > 0)
            {
                Doc.ApplyBulkFields(cutRecs, cutAfter, "切り取り", cutFocusRec, cutFocusCol);
            }
            if (Notify != null) Notify((cut ? "切り取りました" : "コピーしました") + "（" + rowsN.ToString("N0") + " 行・" + cells.ToString("N0") + " セル。Excel に貼り付けできます）");
        }
        public void ClearSelectedValues()
        {
            if (Doc == null || RowCount == 0) return;
            if (Doc.ReadOnly) { if (Notify != null) Notify("読み取り専用です"); return; }
            if (SelectedRowCount > 0)
            {
                List<int> sel = SelectedRecs();
                long cellCount = 0;
                for (int i = 0; i < sel.Count; i++) cellCount += Doc.Recs[sel[i]].F.Length;
                if (cellCount > 1000 && Confirm != null && !Confirm(cellCount.ToString("N0") + " セルの値を消去しますか？")) return;
                List<Rec> modRecs = new List<Rec>(sel.Count);
                List<string[]> modAfter = new List<string[]>(sel.Count);
                int firstRec = -1;
                for (int i = 0; i < sel.Count; i++)
                {
                    int rec = sel[i];
                    Rec r = Doc.Recs[rec];
                    bool any = false;
                    for (int c = 0; c < r.F.Length; c++) if (r.F[c].Length > 0) { any = true; break; }
                    if (!any) continue;
                    string[] a = new string[r.F.Length];
                    for (int c = 0; c < a.Length; c++) a[c] = "";
                    modRecs.Add(r); modAfter.Add(a);
                    if (firstRec < 0) firstRec = rec;
                }
                if (modRecs.Count > 0) Doc.ApplyBulkFields(modRecs, modAfter, "値の消去", firstRec, 0);
                return;
            }
            if (SelectedCells.Count > 2000000) return;
            if (SelectedCells.Count > 1000 && Confirm != null && !Confirm(SelectedCells.Count.ToString("N0") + " セルの値を消去しますか？")) return;
            Dictionary<int, List<int>> byRec = new Dictionary<int, List<int>>();
            List<int> order = new List<int>();
            foreach (DataGridViewCell c in SelectedCells)
            {
                int rec = RecAt(c.RowIndex);
                if (rec < 0) continue;
                List<int> cols;
                if (!byRec.TryGetValue(rec, out cols)) { cols = new List<int>(); byRec[rec] = cols; order.Add(rec); }
                cols.Add(c.ColumnIndex);
            }
            List<Rec> cRecs = new List<Rec>(order.Count);
            List<string[]> cAfter = new List<string[]>(order.Count);
            int focusRec = -1, focusCol = -1;
            for (int i = 0; i < order.Count; i++)
            {
                int rec = order[i];
                Rec r = Doc.Recs[rec];
                List<int> cols = byRec[rec];
                string[] a = null;
                for (int k = 0; k < cols.Count; k++)
                {
                    int col = cols[k];
                    if (col < 0 || col >= r.F.Length || r.F[col].Length == 0) continue;
                    if (a == null) a = (string[])r.F.Clone();
                    a[col] = "";
                    if (focusRec < 0) { focusRec = rec; focusCol = col; }
                }
                if (a != null) { cRecs.Add(r); cAfter.Add(a); }
            }
            if (cRecs.Count > 0) Doc.ApplyBulkFields(cRecs, cAfter, "値の消去", focusRec, focusCol);
        }
        public void PasteClipboard()
        {
            if (Doc == null) return;
            if (Doc.ReadOnly) { if (Notify != null) Notify("読み取り専用です"); return; }
            string text;
            try { text = Clipboard.GetText(); } catch (ExternalException) { text = null; }
            if (string.IsNullOrEmpty(text)) { if (Notify != null) Notify("クリップボードに文字列がありません"); return; }
            PasteText(text);
        }
        public void PasteText(string text)
        {
            List<string[]> rows = Codec.ParseClipboard(text);
            if (rows.Count == 0) return;
            if (RowCount == 0)
            {
                bool needHeader = Doc.Recs.Count == 0 && Doc.S.HasHeader;
                List<string[]> ins = rows;
                int insertAt = Doc.Recs.Count;
                if (needHeader)
                {
                    int w = Doc.ExpectedColumns;
                    foreach (string[] r in rows) if (r.Length > w) w = r.Length;
                    string[] h = new string[w];
                    string[] vn = Doc.VarNames;
                    for (int k = 0; k < w; k++) h[k] = (k < vn.Length && vn[k].Length > 0) ? vn[k] : ("COLUMN" + (k + 1));
                    ins = new List<string[]>(rows.Count + 1);
                    ins.Add(h);
                    ins.AddRange(rows);
                    insertAt = 0;
                }
                int firstData = needHeader ? 1 : insertAt;
                Doc.InsertRecs(insertAt, ins, "貼り付け", 0);
                if (view != null) PinRange(firstData, rows.Count);
                GoTo(firstData, 0);
                RaiseDetailSync();
                return;
            }
            int r0 = ActiveRowIndex;
            int c0 = (SelectedRowCount > 0 && (CurrentCell == null || CurrentCell.RowIndex != r0))
                ? 0
                : (CurrentCell != null ? CurrentCell.ColumnIndex : 0);
            if (r0 < 0 || c0 < 0) return;
            // 1 つの値を複数のセルに貼り付ける（Excel と同じ）
            if (rows.Count == 1 && rows[0].Length == 1 && SelectedCells.Count > 1 && SelectedCells.Count <= 200000)
            {
                string pv = rows[0][0] ?? "";
                Dictionary<int, List<int>> byRec = new Dictionary<int, List<int>>();
                List<int> order = new List<int>();
                foreach (DataGridViewCell c in SelectedCells)
                {
                    int rec = RecAt(c.RowIndex);
                    if (rec < 0) continue;
                    List<int> cols;
                    if (!byRec.TryGetValue(rec, out cols)) { cols = new List<int>(); byRec[rec] = cols; order.Add(rec); }
                    cols.Add(c.ColumnIndex);
                }
                List<Rec> modRecs = new List<Rec>(order.Count);
                List<string[]> modAfter = new List<string[]>(order.Count);
                int fRec = -1, fCol = -1;
                for (int i = 0; i < order.Count; i++)
                {
                    int rec = order[i];
                    Rec r = Doc.Recs[rec];
                    List<int> cols = byRec[rec];
                    int maxC = r.F.Length;
                    bool diff = false;
                    for (int k = 0; k < cols.Count; k++)
                    {
                        int col = cols[k];
                        if (col < r.F.Length) { if (!string.Equals(r.F[col], pv)) diff = true; }
                        else if (pv.Length > 0) { diff = true; if (col + 1 > maxC) maxC = col + 1; }
                    }
                    if (!diff) continue;
                    string[] a = new string[maxC];
                    Array.Copy(r.F, a, r.F.Length);
                    for (int k = r.F.Length; k < maxC; k++) a[k] = "";
                    for (int k = 0; k < cols.Count; k++)
                    {
                        int col = cols[k];
                        if (col < maxC) { a[col] = pv; if (fRec < 0) { fRec = rec; fCol = col; } }
                    }
                    modRecs.Add(r); modAfter.Add(a);
                }
                if (modRecs.Count > 0) Doc.ApplyBulkFields(modRecs, modAfter, "貼り付け", fRec, fCol);
                return;
            }
            int width = 0;
            foreach (string[] r in rows) width = Math.Max(width, r.Length);
            int need = r0 + rows.Count - RowCount;
            if (need > 0 && Confirm != null && !Confirm("貼り付ける行が、表の最後の行を " + need.ToString("N0") + " 行超えます。末尾に " + need.ToString("N0") + " 行を追加して貼り付けますか？\r\n（［いいえ］で貼り付けを中止します）")) return;
            int maxCol = c0 + width;
            int colsCount = Math.Max(Doc.ColumnCount, Doc.VarNames.Length);
            if (maxCol > colsCount && Confirm != null && !Confirm("貼り付けると、列が " + (maxCol - colsCount) + " 列増えます（変数名の無い列は JMeter に読まれません）。貼り付けますか？")) return;
            Doc.BeginBatch("貼り付け");
            try
            {
                if (need > 0)
                {
                    List<string[]> blank = new List<string[]>(need);
                    for (int i = 0; i < need; i++) blank.Add(Doc.NewRowFields());
                    int at = Doc.Recs.Count;
                    Doc.InsertRecs(at, blank, "行の追加", c0);
                    if (view != null) for (int i = 0; i < need; i++) { Pinned.Add(Doc.Recs[at + i]); view.Add(at + i); }
                    if (RowCount != ViewCount) RowCount = ViewCount;
                }
                List<Rec> modRecs = new List<Rec>(rows.Count);
                List<string[]> modAfter = new List<string[]>(rows.Count);
                int fRec = -1, fCol = -1;
                for (int i = 0; i < rows.Count; i++)
                {
                    int rec = RecAt(r0 + i);
                    if (rec < 0) break;
                    Rec r = Doc.Recs[rec];
                    string[] src = rows[i];
                    int newLen = r.F.Length;
                    bool diff = false;
                    for (int j = 0; j < src.Length; j++)
                    {
                        string pv = src[j] ?? "";
                        int col = c0 + j;
                        if (col < r.F.Length) { if (!string.Equals(r.F[col], pv)) diff = true; }
                        else if (pv.Length > 0) { diff = true; if (col + 1 > newLen) newLen = col + 1; }
                    }
                    if (!diff) continue;
                    string[] a = new string[newLen];
                    Array.Copy(r.F, a, r.F.Length);
                    for (int k = r.F.Length; k < newLen; k++) a[k] = "";
                    for (int j = 0; j < src.Length; j++)
                    {
                        string pv = src[j] ?? "";
                        int col = c0 + j;
                        if (col < newLen) a[col] = pv;
                    }
                    modRecs.Add(r); modAfter.Add(a);
                    if (fRec < 0) { fRec = rec; fCol = c0; }
                }
                if (modRecs.Count > 0) Doc.ApplyBulkFields(modRecs, modAfter, "貼り付け", fRec, fCol);
            }
            finally { Doc.EndBatch(); }
            if (Notify != null) Notify("貼り付けました（" + rows.Count.ToString("N0") + " 行 × " + width + " 列）");
        }

        // ---------------------------------------------------------- 行の操作
        public void InsertRows(bool below, bool duplicate)
        {
            if (Doc == null) return;
            if (Doc.ReadOnly) { if (Notify != null) Notify("読み取り専用です"); return; }
            if (IsCurrentCellInEditMode) EndEdit();
            List<int> sel = SelectedRecs();
            sel.Sort();
            int col = CurrentCol < 0 ? 0 : CurrentCol;
            List<string[]> rows = new List<string[]>();
            int at;
            if (sel.Count == 0) { at = Doc.Recs.Count; rows.Add(Doc.NewRowFields()); }
            else if (duplicate)
            {
                foreach (int rec in sel) rows.Add((string[])Doc.Recs[rec].F.Clone());
                at = sel[sel.Count - 1] + 1;
            }
            else
            {
                for (int i = 0; i < sel.Count; i++) rows.Add(Doc.NewRowFields());
                at = below ? sel[sel.Count - 1] + 1 : sel[0];
            }
            if (Doc.Recs.Count == 0 && Doc.S.HasHeader)
            {
                string[] h = Doc.NewRowFields();
                for (int k = 0; k < h.Length; k++) h[k] = "COLUMN" + (k + 1);
                rows.Insert(0, h);
            }
            Doc.InsertRecs(at, rows, duplicate ? "行の複製" : "行の挿入", col);
            if (view != null) { for (int i = 0; i < rows.Count; i++) if (at + i < Doc.Recs.Count) Pinned.Add(Doc.Recs[at + i]); Reapply(); }
            ClearSelection();
            GoTo(Math.Max(Doc.HeaderOffset, at), col);
            RaiseDetailSync();
            if (Notify != null) Notify((duplicate ? "行を複製しました" : "行を挿入しました") + "（" + rows.Count + " 行）");
        }
        public void DeleteSelectedRows()
        {
            if (Doc == null || RowCount == 0) return;
            if (Doc.ReadOnly) { if (Notify != null) Notify("読み取り専用です"); return; }
            if (IsCurrentCellInEditMode) EndEdit();
            List<int> sel = SelectedRecs();
            if (sel.Count == 0) return;
            if (sel.Count > 1 && Confirm != null && !Confirm(sel.Count.ToString("N0") + " 行を削除しますか？（元に戻す: Ctrl+Z）")) return;
            int col = CurrentCol;
            int first = int.MaxValue;
            int firstView = int.MaxValue;
            foreach (int x in sel)
            {
                first = Math.Min(first, x);
                if (view != null) { int vr = RowOf(x); if (vr >= 0 && vr < firstView) firstView = vr; }
            }
            Doc.DeleteRecs(sel, "行の削除");
            ClearSelection();
            if (RowCount > 0)
            {
                if (view != null && firstView < int.MaxValue)
                {
                    int nextRec = RecAt(Math.Min(firstView, RowCount - 1));
                    if (nextRec >= 0) GoTo(nextRec, col);
                }
                else GoTo(Math.Min(first, Doc.Recs.Count - 1), col);
            }
            RaiseDetailSync();
            if (Notify != null) Notify(sel.Count.ToString("N0") + " 行を削除しました（元に戻す: Ctrl+Z）");
        }
        public void MoveSelectedRows(int delta)
        {
            if (Doc == null || RowCount == 0) return;
            if (Doc.ReadOnly) { if (Notify != null) Notify("読み取り専用です"); return; }
            if (view != null) { if (Notify != null) Notify("絞り込み中は行を移動できません（絞り込みを解除してください）"); return; }
            if (IsCurrentCellInEditMode) EndEdit();
            List<int> sel = SelectedRecs();
            if (sel.Count == 0) return;
            sel.Sort();
            for (int i = 1; i < sel.Count; i++) if (sel[i] != sel[i - 1] + 1) { if (Notify != null) Notify("連続した行を選択してください"); return; }
            int col = CurrentCol;
            bool rowsSelected = SelectedRowCount > 0;
            int curRec = ActiveRec;
            if (curRec < 0) curRec = sel[0];
            if (!Doc.MoveRecs(sel[0], sel.Count, delta)) return;
            syncingSelection = true;
            try
            {
                ClearSelection();
                GoTo(curRec + delta, col);
                if (rowsSelected)
                {
                    for (int i = 0; i < sel.Count; i++) { int row = RowOf(sel[i] + delta); if (row >= 0) Rows[row].Selected = true; }
                    activeRow = RowOf(curRec + delta);
                }
                InvalidateSelCache();
            }
            finally { syncingSelection = false; }
            RefreshActiveRowHeader();
            RaiseDetailSync();
        }

        // ---------------------------------------------------------- 検索・置換
        public bool FindNext(string text, bool matchCase, bool whole, bool currentColOnly, bool forward)
        {
            if (Doc == null || RowCount == 0 || string.IsNullOrEmpty(text)) return false;
            int nr = RowCount, nc = ColumnCount;
            if (nc == 0) return false;
            StringComparison cmp = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            int textLen = text.Length;
            int r0 = CurrentCell == null ? 0 : CurrentCell.RowIndex;
            int c0 = CurrentCell == null ? (forward ? -1 : 0) : CurrentCell.ColumnIndex;
            int onlyCol = currentColOnly && CurrentCell != null ? CurrentCell.ColumnIndex : -1;
            List<Rec> recs = Doc.Recs;
            int off = Doc.HeaderOffset;
            if (onlyCol >= 0)
            {
                for (int step = 1; step <= nr; step++)
                {
                    int r = forward ? (r0 + step) % nr : (r0 - step + nr) % nr;
                    int rec = view != null ? view[r] : (r + off);
                    if (rec < 0 || rec >= recs.Count) continue;
                    string[] f = recs[rec].F;
                    if (onlyCol >= f.Length) continue;
                    string v = f[onlyCol];
                    bool hit = whole ? (v.Length == textLen && string.Equals(v, text, cmp)) : (v.Length >= textLen && v.IndexOf(text, cmp) >= 0);
                    if (hit)
                    {
                        ClearSelection();
                        activeRow = r;
                        CurrentCell = this[onlyCol, r];
                        RefreshActiveRowHeader();
                        RaiseDetailSync();
                        return true;
                    }
                }
                return false;
            }
            for (int step = 0; step <= nr; step++)
            {
                int r = forward ? (r0 + step) % nr : (r0 - step + nr) % nr;
                int rec = view != null ? view[r] : (r + off);
                if (rec < 0 || rec >= recs.Count) continue;
                string[] f = recs[rec].F;
                int lim = Math.Min(nc, f.Length);
                if (lim <= 0) continue;
                if (forward)
                {
                    int cStart = (step == 0) ? (c0 + 1) : 0;
                    int cEnd = (step == nr) ? Math.Min(c0 + 1, lim) : lim;
                    for (int c = cStart; c < cEnd; c++)
                    {
                        string v = f[c];
                        if (whole ? (v.Length == textLen && string.Equals(v, text, cmp)) : (v.Length >= textLen && v.IndexOf(text, cmp) >= 0))
                        {
                            ClearSelection();
                            activeRow = r;
                            CurrentCell = this[c, r];
                            RefreshActiveRowHeader();
                            RaiseDetailSync();
                            return true;
                        }
                    }
                }
                else
                {
                    int cStart = (step == 0) ? Math.Min(c0 - 1, lim - 1) : (lim - 1);
                    int cEnd = (step == nr) ? Math.Max(0, c0) : 0;
                    for (int c = cStart; c >= cEnd; c--)
                    {
                        string v = f[c];
                        if (whole ? (v.Length == textLen && string.Equals(v, text, cmp)) : (v.Length >= textLen && v.IndexOf(text, cmp) >= 0))
                        {
                            ClearSelection();
                            activeRow = r;
                            CurrentCell = this[c, r];
                            RefreshActiveRowHeader();
                            RaiseDetailSync();
                            return true;
                        }
                    }
                }
            }
            return false;
        }
        public bool CurrentMatches(string text, bool matchCase, bool whole)
        {
            if (CurrentCell == null) return false;
            int rec = CurrentRec;
            return rec >= 0 && CsvDoc.Match(Doc.Recs[rec].Get(CurrentCol), text, matchCase, whole);
        }
        public bool ReplaceCurrent(string text, string repl, bool matchCase, bool whole)
        {
            if (Doc == null || Doc.ReadOnly || !CurrentMatches(text, matchCase, whole)) return false;
            int rec = CurrentRec, col = CurrentCol, cnt;
            string v = CsvDoc.ReplaceText(Doc.Recs[rec].Get(col), text, repl, matchCase, whole, out cnt);
            Doc.SetCell(rec, col, v);
            return true;
        }
        public int ReplaceAll(string text, string repl, bool matchCase, bool whole, bool currentColOnly)
        {
            if (Doc == null || Doc.ReadOnly || string.IsNullOrEmpty(text)) return 0;
            if (IsCurrentCellInEditMode) EndEdit();
            int onlyCol = currentColOnly && CurrentCell != null ? CurrentCell.ColumnIndex : -1;
            int total = 0, nr = RowCount, off = Doc.HeaderOffset;
            List<Rec> recs = Doc.Recs;
            List<Rec> modRecs = new List<Rec>();
            List<string[]> modAfter = new List<string[]>();
            int firstRec = -1;
            for (int row = 0; row < nr; row++)
            {
                int rec = view != null ? view[row] : (row + off);
                Rec r = recs[rec];
                string[] f = r.F;
                string[] a = null;
                if (onlyCol >= 0)
                {
                    if (onlyCol < f.Length)
                    {
                        int cnt;
                        string v = CsvDoc.ReplaceText(f[onlyCol], text, repl, matchCase, whole, out cnt);
                        if (cnt > 0) { a = (string[])f.Clone(); a[onlyCol] = v; total += cnt; }
                    }
                }
                else
                {
                    for (int c = 0; c < f.Length; c++)
                    {
                        int cnt;
                        string v = CsvDoc.ReplaceText(f[c], text, repl, matchCase, whole, out cnt);
                        if (cnt == 0) continue;
                        if (a == null) a = (string[])f.Clone();
                        a[c] = v; total += cnt;
                    }
                }
                if (a != null)
                {
                    if (firstRec < 0) firstRec = rec;
                    modRecs.Add(r); modAfter.Add(a);
                }
            }
            if (modRecs.Count > 0) Doc.ApplyBulkFields(modRecs, modAfter, "すべて置換", firstRec, onlyCol);
            return total;
        }
    }

    // ------------------------------------------------------------------ 行の詳細の表（列ごとに 変数名・値・状態）
    public class FieldGrid : DataGridView
    {
        public CsvDoc Doc;
        public int Rec = -1;
        readonly List<int> cols = new List<int>();
        string filter = "";
        public float UiScale = 1f;
        public event EventHandler<RecColEventArgs> EditInEditor;
        public event EventHandler UndoRequested;
        public event EventHandler RedoRequested;
        public Action<string> Notify;

        public FieldGrid()
        {
            DoubleBuffered = true;
            VirtualMode = true;
            AllowUserToAddRows = false;
            AllowUserToDeleteRows = false;
            AllowUserToResizeRows = false;
            AllowUserToOrderColumns = false;
            RowHeadersVisible = false;
            SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            MultiSelect = false;
            EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2;
            EnableHeadersVisualStyles = false;
            BorderStyle = BorderStyle.None;
            BackgroundColor = Theme.Back;
            GridColor = Theme.GridLine;
            CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            ShowCellToolTips = true;
            StandardTab = true;
            DefaultCellStyle.BackColor = Theme.Back;
            DefaultCellStyle.ForeColor = Theme.Text;
            DefaultCellStyle.SelectionBackColor = Theme.AccentSoft;
            DefaultCellStyle.SelectionForeColor = Theme.Text;
            ColumnHeadersDefaultCellStyle.BackColor = Theme.Panel2;
            ColumnHeadersDefaultCellStyle.ForeColor = Theme.Text;
            ColumnHeadersDefaultCellStyle.SelectionBackColor = Theme.Panel2;
            string[] heads = { "列", "変数名", "値", "状態" };
            for (int i = 0; i < 4; i++)
            {
                DataGridViewTextBoxColumn c = new DataGridViewTextBoxColumn();
                c.HeaderText = heads[i];
                c.SortMode = DataGridViewColumnSortMode.NotSortable;
                c.ReadOnly = i != 2;
                c.MaxInputLength = 1 << 20;
                Columns.Add(c);
            }
            Columns[0].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            Columns[0].DefaultCellStyle.ForeColor = Theme.Muted;
            Columns[1].DefaultCellStyle.ForeColor = Theme.Accent;
            Columns[2].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        }
        public void ApplyScale(float s)
        {
            UiScale = s;
            Columns[0].Width = (int)(44 * s);
            Columns[1].Width = (int)(150 * s);
            Columns[3].Width = (int)(150 * s);
            Columns[2].MinimumWidth = (int)(80 * s);
            RowTemplate.Height = Font.Height + (int)(8 * s);
            ColumnHeadersHeight = Font.Height + (int)(10 * s);
            Font prevBold = Columns[1].DefaultCellStyle.Font;
            Columns[1].DefaultCellStyle.Font = new Font(Font, FontStyle.Bold);
            if (prevBold != null && !ReferenceEquals(prevBold, Font)) prevBold.Dispose();
        }
        public void Bind(CsvDoc d, int rec)
        {
            if (IsCurrentCellInEditMode)
            {
                if (Doc != null && Rec >= 0 && Rec < Doc.Recs.Count) EndEdit();
                else CancelEdit();
            }
            Doc = d; Rec = rec;
            Rebuild();
        }
        public void SetFilter(string f) { filter = f ?? ""; Rebuild(); }
        bool pushing;
        public void Rebuild()
        {
            if (pushing) { Invalidate(); return; }   // 値の確定の途中（再入を避けて、描き直しだけにする）
            int keep = CurrentField;
            if (IsCurrentCellInEditMode)
            {
                if (Doc != null && Rec >= 0 && Rec < Doc.Recs.Count) EndEdit();
                else CancelEdit();
            }
            cols.Clear();
            if (Doc != null && Rec >= 0 && Rec < Doc.Recs.Count)
            {
                string[] names = Doc.VarNames;
                Rec r = Doc.Recs[Rec];
                int n = Math.Max(Math.Max(Doc.ColumnCount, names.Length), r.F.Length);
                for (int c = 0; c < n; c++)
                {
                    if (filter.Length > 0)
                    {
                        string nm = c < names.Length ? names[c] : "";
                        string v = r.Get(c) ?? "";
                        if (nm.IndexOf(filter, StringComparison.OrdinalIgnoreCase) < 0 && v.IndexOf(filter, StringComparison.OrdinalIgnoreCase) < 0 && (c + 1).ToString() != filter) continue;
                    }
                    cols.Add(c);
                }
            }
            if (RowCount != cols.Count) RowCount = cols.Count;
            if (keep >= 0 && cols.IndexOf(keep) >= 0) SelectField(keep);
            else if (cols.Count > 0 && CurrentField < 0) SelectFirstField();
            Invalidate();
        }
        public int FieldCount { get { return cols.Count; } }
        public int CurrentField { get { DataGridViewCell cc = CurrentCell; if (cc == null || cc.RowIndex < 0 || cc.RowIndex >= cols.Count) return -1; return cols[cc.RowIndex]; } }
        public bool ContainsField(int col) { return cols.IndexOf(col) >= 0; }
        public bool SelectFirstField() { return cols.Count > 0 && SelectField(cols[0]); }
        public bool SelectField(int col)
        {
            if (pushing) return false;
            int k = cols.IndexOf(col);
            if (k < 0) return false;
            try { CurrentCell = this[2, k]; } catch (InvalidOperationException) { return false; }
            return true;
        }
        protected override void OnCellValueNeeded(DataGridViewCellValueEventArgs e)
        {
            base.OnCellValueNeeded(e);
            if (Doc == null || Rec < 0 || Rec >= Doc.Recs.Count || e.RowIndex >= cols.Count) return;
            int c = cols[e.RowIndex];
            string[] names = Doc.VarNames;
            switch (e.ColumnIndex)
            {
                case 0: e.Value = (c + 1).ToString(); break;
                case 1: e.Value = c < names.Length ? (names[c].Length == 0 ? "（空の変数名）" : names[c]) : "（変数なし）"; break;
                case 2: e.Value = Doc.Recs[Rec].Get(c); break;
                default: int lv; e.Value = Doc.FieldStatus(Rec, c, out lv); break;
            }
        }
        protected override void OnCellFormatting(DataGridViewCellFormattingEventArgs e)
        {
            base.OnCellFormatting(e);
            if (Doc == null || Rec < 0 || Rec >= Doc.Recs.Count || e.RowIndex < 0 || e.RowIndex >= cols.Count) return;
            int c = cols[e.RowIndex];
            Rec r = Doc.Recs[Rec];
            string v = r.Get(c);
            string[] names = Doc.VarNames;
            if (e.ColumnIndex == 2)
            {
                if (v == null) { e.Value = "（この行に列がありません）"; e.FormattingApplied = true; e.CellStyle.ForeColor = Theme.Muted; e.CellStyle.SelectionForeColor = Theme.Muted; }
                else if (CsvGrid.NeedsDetail(v)) { e.Value = CsvGrid.Display(v); e.FormattingApplied = true; }
                if (v != null && Doc.HasSpecial(v)) { e.CellStyle.ForeColor = Theme.Warn; e.CellStyle.SelectionForeColor = Theme.Warn; }
                if (v != null && r.CellChanged(c)) e.CellStyle.BackColor = Theme.Changed;
            }
            else if (e.ColumnIndex == 1)
            {
                if (c >= names.Length || names[c].Length == 0) { e.CellStyle.ForeColor = Theme.Warn; e.CellStyle.SelectionForeColor = Theme.Warn; }
            }
            else if (e.ColumnIndex == 3)
            {
                int lv;
                Doc.FieldStatus(Rec, c, out lv);
                Color fc = lv >= 1 ? Theme.Warn : (lv == 0 ? Theme.Accent : Theme.Muted);
                e.CellStyle.ForeColor = fc; e.CellStyle.SelectionForeColor = fc;
            }
        }
        protected override void OnCellToolTipTextNeeded(DataGridViewCellToolTipTextNeededEventArgs e)
        {
            base.OnCellToolTipTextNeeded(e);
            if (Doc == null || Rec < 0 || e.RowIndex < 0 || e.RowIndex >= cols.Count) return;
            string v = Doc.Recs[Rec].Get(cols[e.RowIndex]);
            if (e.ColumnIndex == 2 && v != null && (v.Length > 30 || CsvGrid.NeedsDetail(v))) e.ToolTipText = v.Length > 1500 ? v.Substring(0, 1500) + " …" : v;
        }
        protected override void OnCellDoubleClick(DataGridViewCellEventArgs e)
        {
            base.OnCellDoubleClick(e);
            if (Doc == null || Rec < 0 || e.RowIndex < 0 || e.RowIndex >= cols.Count) return;
            if (e.ColumnIndex != 2)
            {
                try { CurrentCell = this[2, e.RowIndex]; } catch (InvalidOperationException) { return; }
                BeginEdit(true);
            }
        }
        protected override void OnCellBeginEdit(DataGridViewCellCancelEventArgs e)
        {
            base.OnCellBeginEdit(e);
            if (e.Cancel) return;
            if (Doc == null || Doc.ReadOnly || e.ColumnIndex != 2 || e.RowIndex >= cols.Count) { e.Cancel = true; if (Doc != null && Doc.ReadOnly && Notify != null) Notify("読み取り専用です"); return; }
            string v = Doc.Recs[Rec].Get(cols[e.RowIndex]);
            if (CsvGrid.NeedsDetail(v))
            {
                e.Cancel = true;
                EventHandler<RecColEventArgs> h = EditInEditor;
                if (h != null) h(this, new RecColEventArgs(Rec, cols[e.RowIndex]));
            }
        }
        protected override void OnEditingControlShowing(DataGridViewEditingControlShowingEventArgs e)
        {
            base.OnEditingControlShowing(e);
            TextBox tb = e.Control as TextBox;
            if (tb == null || CurrentCell == null || CurrentCell.RowIndex >= cols.Count) return;
            string v = Doc.Recs[Rec].Get(cols[CurrentCell.RowIndex]);
            tb.Text = v ?? "";
        }
        protected override void OnCellValuePushed(DataGridViewCellValueEventArgs e)
        {
            base.OnCellValuePushed(e);
            if (Doc == null || Rec < 0 || e.ColumnIndex != 2 || e.RowIndex >= cols.Count) return;
            string v = (e.Value == null || e.Value is DBNull) ? "" : e.Value.ToString();
            pushing = true;
            try { Doc.SetCell(Rec, cols[e.RowIndex], v); } finally { pushing = false; }
        }
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (!IsCurrentCellInEditMode)
            {
                EventHandler h;
                switch (keyData)
                {
                    case Keys.Control | Keys.Z: h = UndoRequested; if (h != null) h(this, EventArgs.Empty); return true;
                    case Keys.Control | Keys.Y:
                    case Keys.Control | Keys.Shift | Keys.Z: h = RedoRequested; if (h != null) h(this, EventArgs.Empty); return true;
                    case Keys.F2:
                        if (CurrentCell != null && CurrentCell.RowIndex >= 0 && CurrentCell.RowIndex < cols.Count)
                        {
                            if (CurrentCell.ColumnIndex != 2)
                            {
                                try { CurrentCell = this[2, CurrentCell.RowIndex]; } catch (InvalidOperationException) { return true; }
                            }
                            BeginEdit(true);
                            return true;
                        }
                        break;
                    case Keys.Enter:
                        if (CurrentField >= 0) { EventHandler<RecColEventArgs> ee = EditInEditor; if (ee != null) ee(this, new RecColEventArgs(Rec, CurrentField)); }
                        return true;
                    case Keys.Control | Keys.C:
                        if (CurrentField >= 0 && Doc != null && Rec >= 0 && Rec < Doc.Recs.Count)
                        {
                            string v = Doc.Recs[Rec].Get(CurrentField);
                            try
                            {
                                if (string.IsNullOrEmpty(v)) { Clipboard.Clear(); if (Notify != null) Notify("空のセルのためクリップボードを空にしました"); }
                                else { Clipboard.SetText(v); if (Notify != null) Notify("値をコピーしました"); }
                            }
                            catch (ExternalException) { }
                        }
                        return true;
                }
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }
    }

    // ------------------------------------------------------------------ 確認ダイアログの場所一覧（仮想モード）
    public class LocGrid : DataGridView
    {
        CsvDoc doc;
        List<Loc> items;
        string[] names = new string[0];
        int headerOffset;

        public LocGrid()
        {
            DoubleBuffered = true;
            VirtualMode = true;
        }
        public void Bind(CsvDoc d, List<Loc> list)
        {
            doc = d;
            items = list;
            names = d != null ? d.VarNames : new string[0];
            headerOffset = d != null ? d.HeaderOffset : 0;
            int n = list != null ? list.Count : 0;
            if (RowCount > 0) { ClearSelection(); Rows.Clear(); }
            if (n > 0) RowCount = n;
            Invalidate();
        }
        public Loc LocAt(int rowIndex)
        {
            if (items == null || rowIndex < 0 || rowIndex >= items.Count) return null;
            return items[rowIndex];
        }
        protected override void OnCellValueNeeded(DataGridViewCellValueEventArgs e)
        {
            base.OnCellValueNeeded(e);
            if (items == null || e.RowIndex < 0 || e.RowIndex >= items.Count) return;
            Loc l = items[e.RowIndex];
            switch (e.ColumnIndex)
            {
                case 0:
                    if (l.Rec >= headerOffset) e.Value = (l.Rec - headerOffset + 1).ToString("N0");
                    else if (l.Rec >= 0) e.Value = "見出し";
                    else e.Value = "—";
                    break;
                case 1:
                    e.Value = l.Line > 0 ? l.Line.ToString("N0") : "";
                    break;
                case 2:
                    if (l.Col >= 0)
                    {
                        string s = (l.Col + 1).ToString();
                        if (l.Col < names.Length) s += "（" + names[l.Col] + "）";
                        e.Value = s;
                    }
                    else e.Value = "";
                    break;
                default:
                    e.Value = l.Note ?? "";
                    break;
            }
        }
    }

    // ------------------------------------------------------------------ Windows の機能
    public static class Native
    {
        [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, string l);
        [DllImport("kernel32.dll")] static extern IntPtr GetConsoleWindow();
        [DllImport("kernel32.dll")] static extern uint GetConsoleProcessList(uint[] list, uint count);
        [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h, int cmd);
        public static void DpiAware() { try { SetProcessDPIAware(); } catch (Exception) { } }
        public static void Cue(TextBox t, string text) { try { SendMessage(t.Handle, 0x1501, (IntPtr)1, text); } catch (Exception) { } }
        // このアプリのために作られたコンソール（ほかのプロセスが使っていない）だけを隠す（利用者のコンソールから起動した場合は隠さない）
        public static void HideConsole()
        {
            try
            {
                IntPtr h = GetConsoleWindow();
                if (h == IntPtr.Zero) return;
                uint[] list = new uint[8];
                if (GetConsoleProcessList(list, 8) == 1) ShowWindow(h, 0);
            }
            catch (Exception) { }
        }
    }
    // メニュー・ツールバー・ステータスバーの配色（モノトーン + ネイビー）
    public class MonoColors : ProfessionalColorTable
    {
        public override Color MenuItemSelected { get { return Theme.AccentSoft; } }
        public override Color MenuItemBorder { get { return Theme.Accent; } }
        public override Color MenuBorder { get { return Theme.Border; } }
        public override Color MenuItemSelectedGradientBegin { get { return Theme.AccentSoft; } }
        public override Color MenuItemSelectedGradientEnd { get { return Theme.AccentSoft; } }
        public override Color MenuItemPressedGradientBegin { get { return Theme.Panel2; } }
        public override Color MenuItemPressedGradientMiddle { get { return Theme.Panel2; } }
        public override Color MenuItemPressedGradientEnd { get { return Theme.Panel2; } }
        public override Color MenuStripGradientBegin { get { return Theme.Panel; } }
        public override Color MenuStripGradientEnd { get { return Theme.Panel; } }
        public override Color ToolStripGradientBegin { get { return Theme.Back; } }
        public override Color ToolStripGradientMiddle { get { return Theme.Back; } }
        public override Color ToolStripGradientEnd { get { return Theme.Back; } }
        public override Color ToolStripBorder { get { return Theme.Border; } }
        public override Color ToolStripDropDownBackground { get { return Theme.Back; } }
        public override Color ImageMarginGradientBegin { get { return Theme.Panel; } }
        public override Color ImageMarginGradientMiddle { get { return Theme.Panel; } }
        public override Color ImageMarginGradientEnd { get { return Theme.Panel; } }
        public override Color ButtonSelectedHighlight { get { return Theme.AccentSoft; } }
        public override Color ButtonSelectedHighlightBorder { get { return Theme.Accent; } }
        public override Color ButtonSelectedGradientBegin { get { return Theme.AccentSoft; } }
        public override Color ButtonSelectedGradientMiddle { get { return Theme.AccentSoft; } }
        public override Color ButtonSelectedGradientEnd { get { return Theme.AccentSoft; } }
        public override Color ButtonSelectedBorder { get { return Theme.Accent; } }
        public override Color ButtonPressedGradientBegin { get { return Theme.Panel2; } }
        public override Color ButtonPressedGradientMiddle { get { return Theme.Panel2; } }
        public override Color ButtonPressedGradientEnd { get { return Theme.Panel2; } }
        public override Color ButtonPressedBorder { get { return Theme.Accent; } }
        public override Color ButtonCheckedGradientBegin { get { return Theme.AccentSoft; } }
        public override Color ButtonCheckedGradientMiddle { get { return Theme.AccentSoft; } }
        public override Color ButtonCheckedGradientEnd { get { return Theme.AccentSoft; } }
        public override Color ButtonCheckedHighlight { get { return Theme.AccentSoft; } }
        public override Color CheckBackground { get { return Theme.AccentSoft; } }
        public override Color CheckSelectedBackground { get { return Theme.AccentSoft; } }
        public override Color CheckPressedBackground { get { return Theme.AccentSoft; } }
        public override Color SeparatorDark { get { return Theme.Border; } }
        public override Color SeparatorLight { get { return Theme.Back; } }
        public override Color StatusStripGradientBegin { get { return Theme.Panel; } }
        public override Color StatusStripGradientEnd { get { return Theme.Panel; } }
        public override Color GripDark { get { return Theme.Border; } }
        public override Color GripLight { get { return Theme.Back; } }
        public override Color OverflowButtonGradientBegin { get { return Theme.Panel; } }
        public override Color OverflowButtonGradientMiddle { get { return Theme.Panel; } }
        public override Color OverflowButtonGradientEnd { get { return Theme.Panel2; } }
    }
    // アイコン（Segoe Fluent Icons / Segoe MDL2 Assets の記号を描いた画像）
    public static class Icons
    {
        static string family;
        public static Bitmap Glyph(string glyph, Color color, int size)
        {
            if (family == null)
            {
                family = "";
                foreach (string f in new string[] { "Segoe Fluent Icons", "Segoe MDL2 Assets" })
                {
                    using (Font t = new Font(f, 10f)) { if (t.Name == f) { family = f; break; } }
                }
            }
            if (family.Length == 0) return null;
            Bitmap b = new Bitmap(size, size);
            using (Graphics g = Graphics.FromImage(b))
            using (Font f = new Font(family, size * 0.72f, GraphicsUnit.Pixel))
            using (SolidBrush br = new SolidBrush(color))
            using (StringFormat sf = new StringFormat())
            {
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                sf.Alignment = StringAlignment.Center;
                sf.LineAlignment = StringAlignment.Center;
                g.DrawString(glyph, f, br, new RectangleF(0, 0, size, size), sf);
            }
            return b;
        }
    }

    // ==================================================================
    //  CSV データ分布分析エンジン（フォルダ配下の CSV を一括分析）
    // ==================================================================
    public sealed class AnalyzeTarget
    {
        public string FullPath = "";
        public string RelPath = "";
        public ReadSettings Settings = new ReadSettings();
        public string SettingSource = "";
        public long FileSize;
        public DateTime LastWriteTime;
    }

    public sealed class AnalyzeOptions
    {
        public string TargetDir = "";
        public bool Recursive = true;
        public bool IncludeTsv = false;
        public int TopN = 10;
        public int MaxDetailSheets = 30;
        public string OutPath = "";
        public string ToolVersion = "";
    }

    public sealed class ValFreq
    {
        public string Value = "";
        public string DisplayValue = "";
        public int Count;
        public double Ratio;
        public double CumRatio;
    }

    public sealed class HistBin
    {
        public string Label = "";
        public double Low;
        public double High;
        public int Count;
        public double Ratio;
        public double CumRatio;
    }

    public sealed class DistAlert
    {
        public int Severity;         // 2 = 警告 / 1 = 注意
        public string SeverityText = "";
        public string FileRel = "";
        public string ColName = "";
        public string Category = "";
        public string Message = "";
        public string Action = "";
    }

    public sealed class ColDist
    {
        public int ColIndex;
        public string ColName = "";
        public string InferredType = "";
        public int TotalRows;
        public int NonEmptyCount;
        public int EmptyCount;
        public int MissingCount;
        public int DistinctCount;
        public int DuplicateCount;
        public double EmptyRate;
        public double UniqueRate;
        public string ModeValue = "";
        public int ModeCount;
        public double Top1Rate;
        public double Top3Rate;
        public double Top5Rate;
        public double NormEntropy = double.NaN;
        public string DistLabel = "";
        public int MinLen;
        public int MaxLen;
        public double AvgLen;
        public int TrimSpaceCount;
        public int MultilineTabCount;
        public bool IsNumeric;
        public int NumericCount;
        public double NumMin = double.NaN;
        public double NumQ1 = double.NaN;
        public double NumMedian = double.NaN;
        public double NumMean = double.NaN;
        public double NumQ3 = double.NaN;
        public double NumP90 = double.NaN;
        public double NumP95 = double.NaN;
        public double NumMax = double.NaN;
        public double NumStdDev = double.NaN;
        public double NumIqr = double.NaN;
        public int ZeroCount;
        public int NegativeCount;
        public bool IsDate;
        public string DateMinText = "";
        public string DateMaxText = "";
        public bool IsJson;
        public int JsonValidCount;
        public int JsonInvalidCount;
        public List<ValFreq> TopValues = new List<ValFreq>();
        public int OtherDistinctCount;
        public int OtherCount;
        public double OtherRatio;
        public List<HistBin> Histogram = new List<HistBin>();
        public bool HasWarning;
        public bool HasCaution;
        public List<string> Notes = new List<string>();
        public string NotesText { get { return Notes.Count > 0 ? string.Join("／", Notes.ToArray()) : "－"; } }
    }

    public sealed class FileDist
    {
        public string FullPath = "";
        public string RelPath = "";
        public string FileName = "";
        public string SheetName = "";
        public long FileSize;
        public DateTime LastWriteTime;
        public string EncKey = "";
        public string EncLabel = "";
        public string Newline = "";
        public string DelimName = "";
        public bool Quoted;
        public string SettingSource = "";
        public string LoadError = "";
        public int TotalRecords;
        public int DataRows;
        public int ColCount;
        public long TotalCells;
        public long EmptyCells;
        public long MissingCells;
        public double EmptyRate;
        public int DupRowCount;
        public double DupRowRate;
        public int DistinctRowCount;
        public int JmErrors;
        public int JmWarnings;
        public int JmInfos;
        public List<string> JmIssueLines = new List<string>();
        public int WarnColCount;
        public int CautionColCount;
        public double AvgUniqueRate = double.NaN;
        public string Judgment = "OK"; // OK / 注意 / 要確認
        public string SummaryNotes = "";
        public List<ColDist> Columns = new List<ColDist>();
        public List<DistAlert> Alerts = new List<DistAlert>();
    }

    public sealed class FolderDist
    {
        public string TargetDir = "";
        public DateTime GeneratedAt;
        public AnalyzeOptions Options;
        public List<FileDist> Files = new List<FileDist>();
        public List<DistAlert> AllAlerts = new List<DistAlert>();
        public int TotalFiles;
        public int ReadableFiles;
        public int ErrorFiles;
        public long TotalDataRows;
        public int TotalCols;
        public long TotalBytes;
        public long TotalCells;
        public long TotalEmptyCells;
        public double OverallEmptyRate;
        public int TotalJmErrors;
        public int TotalJmWarnings;
        public int AlertColCount;
        public int DupRowFileCount;
        public double AvgUniqueRate = double.NaN;
        public int NumericColCount;
        public int WarnAlertCount;
        public int CautionAlertCount;
    }

    public static class CsvAnalyzer
    {
        static readonly string[] DateFormats = new string[]
        {
            "yyyy-MM-dd", "yyyy/MM/dd",
            "yyyy-MM-dd HH:mm:ss", "yyyy/MM/dd HH:mm:ss",
            "yyyy-MM-dd HH:mm:ss.fff", "yyyy/MM/dd HH:mm:ss.fff",
            "yyyy-MM-ddTHH:mm:ss", "yyyy-MM-ddTHH:mm:ssZ",
            "yyyy-MM-ddTHH:mm:ss.fff", "yyyy-MM-ddTHH:mm:ss.fffZ",
            "yyyy-MM-ddTHH:mm:sszzz", "yyyy-MM-ddTHH:mm:ss.fffzzz",
            "yyyy-MM-dd HH:mm", "yyyy/MM/dd HH:mm",
            "yyyyMMdd"
        };

        public static string PreviewValue(string s, int maxLen)
        {
            if (s == null) return "";
            StringBuilder sb = new StringBuilder(Math.Min(s.Length, maxLen + 8));
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (c == '\r')
                {
                    if (i + 1 < s.Length && s[i + 1] == '\n') i++;
                    sb.Append("↵");
                }
                else if (c == '\n') sb.Append("↵");
                else if (c == '\t') sb.Append("→");
                else sb.Append(c);
                if (sb.Length >= maxLen)
                {
                    if (i + 1 < s.Length) sb.Append("…");
                    break;
                }
            }
            return sb.ToString();
        }

        static bool IsZeroPaddedCode(string s)
        {
            if (s.Length < 2 || s[0] != '0') return false;
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (c < '0' || c > '9') return false;
            }
            return true;
        }

        static bool TryParseStrictNumber(string s, out double val, out bool isInt)
        {
            val = 0.0;
            isInt = false;
            if (string.IsNullOrEmpty(s)) return false;
            // 前後空白付きは数値型とみなさない（空白混入を見逃さないため）
            if (char.IsWhiteSpace(s[0]) || char.IsWhiteSpace(s[s.Length - 1])) return false;
            if (IsZeroPaddedCode(s)) return false;
            if (!double.TryParse(s, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent, CultureInfo.InvariantCulture, out val))
                return false;
            if (double.IsNaN(val) || double.IsInfinity(val)) return false;
            isInt = (s.IndexOf('.') < 0 && s.IndexOf('e') < 0 && s.IndexOf('E') < 0);
            return true;
        }

        static bool TryParseStrictDate(string s, out DateTime dt)
        {
            dt = DateTime.MinValue;
            if (s.Length < 8 || s.Length > 35) return false;
            char c0 = s[0];
            if (c0 < '0' || c0 > '9') return false;
            bool hasSep = (s.IndexOf('-') >= 0 || s.IndexOf('/') >= 0 || s.IndexOf(':') >= 0);
            if (!hasSep) return false;
            return DateTime.TryParseExact(s, DateFormats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out dt);
        }

        static double PercentileInc(double[] sorted, double p)
        {
            int n = sorted.Length;
            if (n == 0) return double.NaN;
            if (n == 1) return sorted[0];
            double pos = p * (n - 1);
            int lo = (int)Math.Floor(pos);
            int hi = (int)Math.Ceiling(pos);
            if (lo < 0) lo = 0;
            if (hi >= n) hi = n - 1;
            if (lo == hi) return sorted[lo];
            return sorted[lo] + (pos - lo) * (sorted[hi] - sorted[lo]);
        }

        static string FormatEdge(double v, bool integerLike)
        {
            if (integerLike && v == Math.Round(v) && Math.Abs(v) < 1e15)
                return Math.Round(v).ToString("#,##0", CultureInfo.InvariantCulture);
            // 小数桁を固定すると、細かい階級の上下限が同じ文字列になってしまう。
            return v.ToString("R", CultureInfo.InvariantCulture);
        }

        static List<HistBin> BuildHistogram(double[] sorted, bool allInt)
        {
            List<HistBin> bins = new List<HistBin>();
            int n = sorted.Length;
            if (n < 2) return bins;
            double min = sorted[0];
            double max = sorted[n - 1];
            if (max <= min) return bins;
            double range = max - min;
            if (double.IsNaN(range) || double.IsInfinity(range) || range <= 0.0) return bins;

            if (allInt && range <= 9.0 && min + 1.0 > min && max - 1.0 < max)
            {
                int span = (int)Math.Round(range) + 1;
                if (span >= 2 && span <= 10)
                {
                    int[] icounts = new int[span];
                    for (int i = 0; i < n; i++)
                    {
                        int bi = (int)Math.Round(sorted[i] - min);
                        if (bi < 0) bi = 0;
                        if (bi >= span) bi = span - 1;
                        icounts[bi]++;
                    }
                    int icum = 0;
                    for (int b = 0; b < span; b++)
                    {
                        double val = min + b;
                        icum += icounts[b];
                        HistBin hb = new HistBin();
                        hb.Low = val;
                        hb.High = val;
                        hb.Count = icounts[b];
                        hb.Ratio = (double)icounts[b] / n;
                        hb.CumRatio = (double)icum / n;
                        hb.Label = FormatEdge(val, true);
                        bins.Add(hb);
                    }
                    return bins;
                }
            }

            int k = (int)Math.Ceiling(Math.Log(n, 2.0) + 1.0);
            if (k < 5) k = 5;
            if (k > 10) k = 10;

            // (値 - 最小値) / 幅 を切り捨てると、0.3 など境界上の値が一つ前の階級に入る。
            // CSV の十進表記を復元できる範囲では境界を十進数で求め、表示にも集計にも同じ境界を使う。
            var inv = CultureInfo.InvariantCulture;
            decimal dmin = 0, dmax = 0;
            bool useDecimal = Math.Abs(min) < 1e27 && Math.Abs(max) < 1e27 &&
                decimal.TryParse(min.ToString("R", inv), NumberStyles.Float, inv, out dmin) &&
                decimal.TryParse(max.ToString("R", inv), NumberStyles.Float, inv, out dmax) &&
                double.Parse(dmin.ToString(inv), inv) == min && double.Parse(dmax.ToString(inv), inv) == max;
            double lo = min;
            int cum = 0;
            for (int b = 1; b <= k; b++)
            {
                bool last = b == k;
                double hi = max;
                if (!last)
                {
                    hi = useDecimal
                        ? double.Parse(((dmin * (k - b) + dmax * b) / k).ToString(inv), inv)
                        : min + range * ((double)b / k);
                    if (hi <= lo || hi >= max) continue;
                }
                int start = cum;
                while (cum < n && (last || sorted[cum] < hi)) cum++;
                HistBin hb = new HistBin();
                hb.Low = lo;
                hb.High = hi;
                hb.Count = cum - start;
                hb.Ratio = (double)hb.Count / n;
                hb.CumRatio = (double)cum / n;
                hb.Label = FormatEdge(lo, allInt) + " 以上 " + FormatEdge(hi, allInt) + (last ? " 以下" : " 未満");
                bins.Add(hb);
                lo = hi;
            }
            return bins;
        }

        static ulong HashRow(string[] f)
        {
            unchecked
            {
                ulong h = 14695981039346656037UL;
                h = (h ^ (ulong)f.Length) * 1099511628211UL;
                for (int c = 0; c < f.Length; c++)
                {
                    string s = f[c];
                    h = (h ^ 0xFFUL) * 1099511628211UL;
                    if (s != null)
                    {
                        for (int i = 0; i < s.Length; i++)
                            h = (h ^ (ulong)s[i]) * 1099511628211UL;
                    }
                }
                return h;
            }
        }

        static bool RowsEqual(string[] a, string[] b)
        {
            if (a.Length != b.Length) return false;
            for (int i = 0; i < a.Length; i++)
                if (!string.Equals(a[i], b[i], StringComparison.Ordinal)) return false;
            return true;
        }

        static void AddAlert(FileDist fd, int sev, string colName, string cat, string msg, string action)
        {
            DistAlert a = new DistAlert();
            a.Severity = sev;
            a.SeverityText = sev >= 2 ? "警告" : "注意";
            a.FileRel = fd.RelPath;
            a.ColName = colName;
            a.Category = cat;
            a.Message = msg;
            a.Action = action;
            fd.Alerts.Add(a);
        }

        public static FileDist AnalyzeFile(AnalyzeTarget target, AnalyzeOptions opt, Func<bool> cancelled)
        {
            FileDist fd = new FileDist();
            fd.FullPath = target.FullPath;
            fd.RelPath = target.RelPath;
            fd.FileName = Path.GetFileName(target.FullPath);
            fd.FileSize = target.FileSize;
            fd.LastWriteTime = target.LastWriteTime;
            fd.SettingSource = target.SettingSource ?? "";
            ReadSettings rs = target.Settings != null ? target.Settings.Clone() : new ReadSettings();
            fd.DelimName = ReadSettings.DelimName(rs.Delimiter);
            fd.Quoted = rs.Quoted;

            LoadJob lj = new LoadJob();
            lj.Path = target.FullPath;
            lj.S = rs;
            lj.RunSync();
            if (cancelled != null && cancelled()) return fd;
            if (!string.IsNullOrEmpty(lj.Error) || lj.Result == null)
            {
                fd.LoadError = string.IsNullOrEmpty(lj.Error) ? "ファイルを読み込めませんでした。" : lj.Error;
                fd.Judgment = "要確認";
                fd.SummaryNotes = "読み込みエラー: " + fd.LoadError;
                AddAlert(fd, 2, "（ファイル全体）", "読み込み", "CSV を読み込めませんでした: " + fd.LoadError, "ファイルの文字コード・権限・サイズ（256MB以下）を確認してください。");
                return fd;
            }

            CsvDoc doc = lj.Result;
            fd.EncKey = doc.EncKey;
            fd.EncLabel = Codec.EncLabel(doc.EncKey);
            fd.Newline = doc.Newline == "\n" ? "LF" : (doc.Newline == "\r" ? "CR" : "CRLF");
            fd.TotalRecords = doc.Recs.Count;
            int off = doc.HeaderOffset;
            int dataRows = doc.DataCount;
            fd.DataRows = dataRows;

            // JMeter 互換チェック（ストリーム実行で省メモリ）
            Output built = doc.Build(false, null, cancelled);
            if (cancelled != null && cancelled()) return fd;
            CheckResult cr = Validator.Run(doc, built, null, cancelled);
            if (cancelled != null && cancelled()) return fd;
            if (cr != null)
            {
                fd.JmErrors = cr.Errors;
                fd.JmWarnings = cr.Warnings;
                fd.JmInfos = cr.Infos;
                foreach (Issue iss in cr.Issues)
                {
                    string line = "[" + iss.LevelText + "] " + iss.Title + "（" + iss.Where(off) + (iss.Count > 1 ? "・" + iss.Count.ToString("N0") + " 件" : "") + "）";
                    fd.JmIssueLines.Add(line);
                    if (iss.Level >= 2)
                        AddAlert(fd, 2, "（JMeter）", "JMeterチェック", iss.Title + "（" + iss.Count.ToString("N0") + " 件）", "JMeter CSV エディタのチェック機能（-Check / F5）で修正案を確認してください。");
                    else if (iss.Level == 1)
                        AddAlert(fd, 1, "（JMeter）", "JMeterチェック", iss.Title + "（" + iss.Count.ToString("N0") + " 件）", "JMeter 読み込み設定および CSV の構造を確認してください。");
                }
            }

            string[] varNames = doc.VarNames ?? new string[0];
            int colCount = Math.Max(doc.ColumnCount, varNames.Length);
            fd.ColCount = colCount;

            if (dataRows == 0)
            {
                fd.Judgment = "要確認";
                string msg = doc.Recs.Count == 0 ? "ファイルが空です（0 行）。" : "データ行が 0 件です（見出し行のみ）。";
                fd.SummaryNotes = msg;
                AddAlert(fd, 2, "（ファイル全体）", "データ件数", msg, "テストデータの行を追加してください。");
                for (int c = 0; c < colCount; c++)
                {
                    ColDist cd = new ColDist();
                    cd.ColIndex = c;
                    cd.ColName = (c < varNames.Length && !string.IsNullOrEmpty(varNames[c])) ? varNames[c] : ("列" + (c + 1));
                    cd.InferredType = "データなし";
                    cd.DistLabel = "データなし";
                    fd.Columns.Add(cd);
                }
                return fd;
            }

            // 完全重複行の検出（64bitハッシュ + 厳密比較）
            Dictionary<ulong, List<int>> rowBuckets = new Dictionary<ulong, List<int>>(Math.Min(dataRows, 65536));
            int dupRows = 0;
            int distinctRows = 0;
            for (int r = off; r < doc.Recs.Count; r++)
            {
                if (cancelled != null && cancelled()) return fd;
                string[] rf = doc.Recs[r].F;
                ulong h = HashRow(rf);
                List<int> list;
                if (!rowBuckets.TryGetValue(h, out list))
                {
                    list = new List<int>(1);
                    list.Add(r);
                    rowBuckets[h] = list;
                    distinctRows++;
                }
                else
                {
                    bool found = false;
                    for (int k = 0; k < list.Count; k++)
                    {
                        if (RowsEqual(doc.Recs[list[k]].F, rf)) { found = true; break; }
                    }
                    if (found) dupRows++;
                    else { list.Add(r); distinctRows++; }
                }
            }
            rowBuckets = null;
            fd.DupRowCount = dupRows;
            fd.DistinctRowCount = distinctRows;
            fd.DupRowRate = (double)dupRows / dataRows;
            if (dupRows > 0)
            {
                AddAlert(fd, 1, "（行全体）", "重複行",
                    "完全一致する重複行が " + dupRows.ToString("N0") + " 行（" + (fd.DupRowRate * 100.0).ToString("0.0", CultureInfo.InvariantCulture) + "%）あります。",
                    "意図した繰り返しデータか確認してください（一意IDが必要なAPIでは重複エラーの原因になります）。");
            }

            int topN = opt != null ? Math.Max(1, Math.Min(100, opt.TopN)) : 10;
            long totalCells = 0;
            long totalEmpty = 0;
            long totalMissing = 0;
            double sumUniqueRate = 0.0;
            int uniqueRateCols = 0;
            int warnCols = 0;
            int cautionCols = 0;

            // 列ごとに集計（1列ずつ辞書を解放し省メモリを維持）
            for (int c = 0; c < colCount; c++)
            {
                if (cancelled != null && cancelled()) return fd;
                ColDist cd = new ColDist();
                cd.ColIndex = c;
                cd.ColName = (c < varNames.Length && !string.IsNullOrEmpty(varNames[c])) ? varNames[c] : ("列" + (c + 1));
                cd.TotalRows = dataRows;

                Dictionary<string, int> freq = new Dictionary<string, int>(StringComparer.Ordinal);
                List<double> nums = new List<double>();
                int emptyCnt = 0;
                int missingCnt = 0;
                int trimCnt = 0;
                int multiTabCnt = 0;
                int minLen = int.MaxValue;
                int maxLen = 0;
                long sumLen = 0;
                int numCnt = 0;
                int decCnt = 0;
                int zeroPadCnt = 0;
                int boolCnt = 0;
                int dateCnt = 0;
                DateTime minDt = DateTime.MaxValue;
                DateTime maxDt = DateTime.MinValue;
                int jsonValid = 0;
                int jsonInvalid = 0;
                int zeroCnt = 0;
                int negCnt = 0;

                for (int r = off; r < doc.Recs.Count; r++)
                {
                    string[] rf = doc.Recs[r].F;
                    if (c >= rf.Length)
                    {
                        missingCnt++;
                        emptyCnt++;
                        continue;
                    }
                    string v = rf[c] ?? "";
                    if (v.Length == 0)
                    {
                        emptyCnt++;
                        continue;
                    }
                    int cur;
                    if (freq.TryGetValue(v, out cur)) freq[v] = cur + 1;
                    else freq[v] = 1;

                    int len = v.Length;
                    if (len < minLen) minLen = len;
                    if (len > maxLen) maxLen = len;
                    sumLen += len;
                    if (char.IsWhiteSpace(v[0]) || char.IsWhiteSpace(v[len - 1])) trimCnt++;
                    if (v.IndexOf('\n') >= 0 || v.IndexOf('\r') >= 0 || v.IndexOf('\t') >= 0) multiTabCnt++;

                    if (Json.LooksLike(v))
                    {
                        if (v.IndexOf("${", StringComparison.Ordinal) >= 0 || Json.Check(v) < 0) jsonValid++; else jsonInvalid++;
                    }
                    else if (string.Equals(v, "true", StringComparison.OrdinalIgnoreCase) || string.Equals(v, "false", StringComparison.OrdinalIgnoreCase))
                    {
                        boolCnt++;
                    }
                    else if (IsZeroPaddedCode(v))
                    {
                        zeroPadCnt++;
                    }
                    else
                    {
                        double dv;
                        bool isInt;
                        if (TryParseStrictNumber(v, out dv, out isInt))
                        {
                            numCnt++;
                            if (!isInt) decCnt++;
                            if (dv == 0.0) zeroCnt++;
                            if (dv < 0.0) negCnt++;
                            nums.Add(dv);
                        }
                        else
                        {
                            DateTime dt;
                            if (TryParseStrictDate(v, out dt))
                            {
                                dateCnt++;
                                if (dt < minDt) minDt = dt;
                                if (dt > maxDt) maxDt = dt;
                            }
                        }
                    }
                }

                int nonEmpty = dataRows - emptyCnt;
                cd.NonEmptyCount = nonEmpty;
                cd.EmptyCount = emptyCnt;
                cd.MissingCount = missingCnt;
                cd.EmptyRate = (double)emptyCnt / dataRows;
                cd.TrimSpaceCount = trimCnt;
                cd.MultilineTabCount = multiTabCnt;
                cd.JsonValidCount = jsonValid;
                cd.JsonInvalidCount = jsonInvalid;

                totalCells += dataRows;
                totalEmpty += emptyCnt;
                totalMissing += missingCnt;

                if (nonEmpty == 0)
                {
                    cd.InferredType = "空のみ";
                    cd.DistLabel = "全て空白";
                    cd.HasWarning = true;
                    cd.Notes.Add("全行が空白（100%）");
                    AddAlert(fd, 2, cd.ColName, "空白", "すべてのデータ行（" + dataRows.ToString("N0") + " 行）が空白です。", "不要な列か、値の設定漏れがないか確認してください。");
                }
                else
                {
                    cd.MinLen = minLen;
                    cd.MaxLen = maxLen;
                    cd.AvgLen = (double)sumLen / nonEmpty;
                    cd.DistinctCount = freq.Count;
                    cd.DuplicateCount = nonEmpty - freq.Count;
                    cd.UniqueRate = (double)freq.Count / nonEmpty;
                    sumUniqueRate += cd.UniqueRate;
                    uniqueRateCols++;

                    // 型判定
                    if (jsonValid + jsonInvalid >= nonEmpty * 0.8)
                    {
                        cd.InferredType = "JSON";
                        cd.IsJson = true;
                    }
                    else if (boolCnt == nonEmpty)
                    {
                        cd.InferredType = "真偽値";
                    }
                    else if (numCnt >= nonEmpty * 0.9)
                    {
                        cd.InferredType = (decCnt == 0) ? "数値(整数)" : "数値(小数)";
                        cd.IsNumeric = true;
                    }
                    else if (zeroPadCnt >= nonEmpty * 0.8)
                    {
                        cd.InferredType = "コード(0埋め)";
                    }
                    else if (dateCnt >= nonEmpty * 0.9)
                    {
                        cd.InferredType = "日時";
                        cd.IsDate = true;
                        cd.DateMinText = minDt.ToString("yyyy/MM/dd HH:mm:ss", CultureInfo.InvariantCulture);
                        cd.DateMaxText = maxDt.ToString("yyyy/MM/dd HH:mm:ss", CultureInfo.InvariantCulture);
                    }
                    else if (numCnt >= nonEmpty * 0.2)
                    {
                        cd.InferredType = "混在(数値/文字)";
                    }
                    else
                    {
                        cd.InferredType = "文字列";
                    }

                    // 頻度上位抽出（降順、同数は辞書順）および正規化エントロピー計算
                    // 高カーディナリティ列では全件ソートを避け、上位 keep 件のみ保持する
                    int distinctCnt = freq.Count;
                    int keep = Math.Max(5, topN);
                    List<KeyValuePair<string, int>> pairs = new List<KeyValuePair<string, int>>(Math.Min(distinctCnt, keep));
                    double entropy = 0.0;
                    double invN = 1.0 / nonEmpty;
                    double invLn2 = 1.0 / Math.Log(2.0);
                    if (distinctCnt <= keep * 4)
                    {
                        foreach (KeyValuePair<string, int> kv in freq)
                        {
                            pairs.Add(kv);
                            double p = kv.Value * invN;
                            entropy -= p * Math.Log(p) * invLn2;
                        }
                        pairs.Sort(delegate(KeyValuePair<string, int> a, KeyValuePair<string, int> b)
                        {
                            int cmp = b.Value.CompareTo(a.Value);
                            return cmp != 0 ? cmp : string.CompareOrdinal(a.Key, b.Key);
                        });
                    }
                    else
                    {
                        foreach (KeyValuePair<string, int> kv in freq)
                        {
                            double p = kv.Value * invN;
                            entropy -= p * Math.Log(p) * invLn2;
                            if (pairs.Count == keep)
                            {
                                KeyValuePair<string, int> worst = pairs[keep - 1];
                                if (kv.Value < worst.Value || (kv.Value == worst.Value && string.CompareOrdinal(kv.Key, worst.Key) >= 0))
                                    continue;
                            }
                            int ins = pairs.Count;
                            while (ins > 0)
                            {
                                KeyValuePair<string, int> prev = pairs[ins - 1];
                                int cmp = kv.Value.CompareTo(prev.Value);
                                if (cmp < 0 || (cmp == 0 && string.CompareOrdinal(kv.Key, prev.Key) >= 0)) break;
                                ins--;
                            }
                            if (pairs.Count == keep) pairs.RemoveAt(keep - 1);
                            pairs.Insert(ins, kv);
                        }
                    }
                    freq = null;

                    if (distinctCnt >= 2)
                    {
                        double maxH = Math.Log(distinctCnt) * invLn2;
                        double norm = maxH > 0 ? entropy / maxH : 0.0;
                        if (norm < 0.0) norm = 0.0;
                        if (norm > 1.0) norm = 1.0;
                        cd.NormEntropy = norm;
                    }

                    cd.ModeValue = PreviewValue(pairs[0].Key, 120);
                    cd.ModeCount = pairs[0].Value;
                    cd.Top1Rate = (double)pairs[0].Value / nonEmpty;
                    int s3 = 0, s5 = 0;
                    for (int k = 0; k < pairs.Count && k < 5; k++)
                    {
                        if (k < 3) s3 += pairs[k].Value;
                        s5 += pairs[k].Value;
                    }
                    cd.Top3Rate = (double)s3 / nonEmpty;
                    cd.Top5Rate = (double)s5 / nonEmpty;

                    int take = Math.Min(topN, pairs.Count);
                    int cumCnt = 0;
                    for (int k = 0; k < take; k++)
                    {
                        ValFreq vf = new ValFreq();
                        vf.Value = pairs[k].Key;
                        vf.DisplayValue = PreviewValue(pairs[k].Key, 200);
                        vf.Count = pairs[k].Value;
                        vf.Ratio = (double)vf.Count / nonEmpty;
                        cumCnt += vf.Count;
                        vf.CumRatio = (double)cumCnt / nonEmpty;
                        cd.TopValues.Add(vf);
                    }
                    cd.OtherDistinctCount = distinctCnt - take;
                    cd.OtherCount = nonEmpty - cumCnt;
                    cd.OtherRatio = (double)cd.OtherCount / nonEmpty;
                    pairs = null;

                    // 分布特性ラベル
                    if (cd.DistinctCount == 1)
                        cd.DistLabel = (nonEmpty == 1) ? "1件のみ" : "単一値(固定)";
                    else if (cd.DistinctCount == nonEmpty)
                        cd.DistLabel = "全件一意";
                    else if (cd.Top1Rate >= 0.80 || (!double.IsNaN(cd.NormEntropy) && cd.NormEntropy < 0.50))
                        cd.DistLabel = "偏り大";
                    else if (cd.Top1Rate >= 0.50 || (!double.IsNaN(cd.NormEntropy) && cd.NormEntropy < 0.80))
                        cd.DistLabel = "やや偏り";
                    else
                        cd.DistLabel = "均等分布";

                    // 数値統計・ヒストグラム
                    if (cd.IsNumeric && nums.Count > 0)
                    {
                        double[] arr = nums.ToArray();
                        Array.Sort(arr);
                        cd.NumericCount = arr.Length;
                        cd.NumMin = arr[0];
                        cd.NumMax = arr[arr.Length - 1];
                        cd.NumQ1 = PercentileInc(arr, 0.25);
                        cd.NumMedian = PercentileInc(arr, 0.50);
                        cd.NumQ3 = PercentileInc(arr, 0.75);
                        cd.NumP90 = PercentileInc(arr, 0.90);
                        cd.NumP95 = PercentileInc(arr, 0.95);
                        cd.NumIqr = cd.NumQ3 - cd.NumQ1;
                        double sum = 0.0;
                        for (int i = 0; i < arr.Length; i++) sum += arr[i];
                        double mean = sum / arr.Length;
                        cd.NumMean = mean;
                        double sq = 0.0;
                        for (int i = 0; i < arr.Length; i++) { double d = arr[i] - mean; sq += d * d; }
                        cd.NumStdDev = Math.Sqrt(sq / arr.Length);
                        cd.ZeroCount = zeroCnt;
                        cd.NegativeCount = negCnt;
                        cd.Histogram = BuildHistogram(arr, decCnt == 0);
                    }
                    nums = null;

                    // 列アラート・所見の付与
                    if (missingCnt > 0)
                    {
                        cd.HasWarning = true;
                        cd.Notes.Add("列欠損 " + missingCnt.ToString("N0") + " 件");
                        AddAlert(fd, 2, cd.ColName, "列欠損",
                            "列が存在しない行が " + missingCnt.ToString("N0") + " 件あります（JMeter では前の行の値が残ります）。",
                            "不足している列を補完してください（-Check / F5 で修正可）。");
                    }
                    if (jsonInvalid > 0)
                    {
                        cd.HasWarning = true;
                        cd.Notes.Add("不正JSON " + jsonInvalid.ToString("N0") + " 件");
                        AddAlert(fd, 2, cd.ColName, "JSON形式",
                            "JSON 形式として不正な値が " + jsonInvalid.ToString("N0") + " 件あります。",
                            "対象行の JSON 構文（括弧・引用符・カンマ）を確認してください。");
                    }
                    if (cd.EmptyRate >= 0.20)
                    {
                        cd.HasCaution = true;
                        cd.Notes.Add("空白率 " + (cd.EmptyRate * 100.0).ToString("0.0", CultureInfo.InvariantCulture) + "%");
                        AddAlert(fd, 1, cd.ColName, "空白率",
                            "空白が " + emptyCnt.ToString("N0") + " 件（" + (cd.EmptyRate * 100.0).ToString("0.0", CultureInfo.InvariantCulture) + "%）あります。",
                            "必須項目でないか、データ生成漏れがないか確認してください。");
                    }
                    else if (emptyCnt > 0)
                    {
                        cd.Notes.Add("空白 " + emptyCnt.ToString("N0") + " 件");
                    }
                    if (cd.DistinctCount == 1 && nonEmpty >= 2)
                    {
                        cd.HasCaution = true;
                        cd.Notes.Add("単一値（固定）");
                        AddAlert(fd, 1, cd.ColName, "単一値",
                            "有効値 " + nonEmpty.ToString("N0") + " 件すべてが同一値「" + PreviewValue(cd.ModeValue, 40) + "」です。",
                            "固定値の列であれば問題ありません。バリエーションが必要な列か確認してください。");
                    }
                    else if (cd.DistinctCount >= 2 && (cd.Top1Rate >= 0.80 || (!double.IsNaN(cd.NormEntropy) && cd.NormEntropy < 0.50)))
                    {
                        cd.HasCaution = true;
                        cd.Notes.Add("偏り大（Top1 " + (cd.Top1Rate * 100.0).ToString("0.0", CultureInfo.InvariantCulture) + "%）");
                        AddAlert(fd, 1, cd.ColName, "分布の偏り",
                            "最頻値「" + PreviewValue(cd.ModeValue, 40) + "」が " + (cd.Top1Rate * 100.0).ToString("0.0", CultureInfo.InvariantCulture) + "% を占有しています（均等度 " + cd.NormEntropy.ToString("0.000", CultureInfo.InvariantCulture) + "）。",
                            "負荷試験の想定比率と一致しているか確認してください。");
                    }
                    if (cd.InferredType == "混在(数値/文字)")
                    {
                        cd.HasCaution = true;
                        cd.Notes.Add("数値/文字列混在");
                        AddAlert(fd, 1, cd.ColName, "型混在",
                            "数値と非数値の文字列が混在しています（数値 " + numCnt.ToString("N0") + " 件 / 有効 " + nonEmpty.ToString("N0") + " 件）。",
                            "異常値・未置換プレースホルダが紛れていないか確認してください。");
                    }
                    if (trimCnt > 0)
                    {
                        cd.Notes.Add("前後空白 " + trimCnt.ToString("N0") + " 件");
                    }
                }

                if (cd.HasWarning) warnCols++;
                else if (cd.HasCaution) cautionCols++;
                fd.Columns.Add(cd);
            }

            fd.TotalCells = totalCells;
            fd.EmptyCells = totalEmpty;
            fd.MissingCells = totalMissing;
            fd.EmptyRate = totalCells > 0 ? (double)totalEmpty / totalCells : 0.0;
            fd.WarnColCount = warnCols;
            fd.CautionColCount = cautionCols;
            if (uniqueRateCols > 0) fd.AvgUniqueRate = sumUniqueRate / uniqueRateCols;

            // ファイル判定と要約所見
            List<string> notes = new List<string>();
            if (fd.JmErrors > 0) notes.Add("JMeterエラー " + fd.JmErrors + " 件");
            if (fd.JmWarnings > 0) notes.Add("JMeter警告 " + fd.JmWarnings + " 件");
            if (warnCols > 0) notes.Add("警告列 " + warnCols + " 列");
            if (cautionCols > 0) notes.Add("注意・偏り列 " + cautionCols + " 列");
            if (dupRows > 0) notes.Add("重複行 " + dupRows.ToString("N0") + " 行");
            if (fd.EmptyCells > 0 && warnCols == 0 && cautionCols == 0) notes.Add("空白セル " + fd.EmptyCells.ToString("N0") + " 件");

            if (fd.JmErrors > 0 || warnCols > 0) fd.Judgment = "要確認";
            else if (fd.JmWarnings > 0 || cautionCols > 0 || dupRows > 0) fd.Judgment = "注意";
            else fd.Judgment = "OK";
            fd.SummaryNotes = notes.Count > 0 ? string.Join("／", notes.ToArray()) : "分布・形式ともに良好";

            return fd;
        }

        public static FolderDist AnalyzeFolder(List<AnalyzeTarget> targets, AnalyzeOptions opt, Action<int, string> progress, Func<bool> cancelled)
        {
            FolderDist res = new FolderDist();
            res.TargetDir = opt != null ? opt.TargetDir : "";
            res.GeneratedAt = DateTime.Now;
            res.Options = opt ?? new AnalyzeOptions();
            res.TotalFiles = targets.Count;

            double sumUnique = 0.0;
            int uniqCols = 0;

            for (int i = 0; i < targets.Count; i++)
            {
                if (cancelled != null && cancelled()) break;
                AnalyzeTarget t = targets[i];
                if (progress != null)
                    progress((int)((long)i * 75L / Math.Max(1, targets.Count)), "分析中 (" + (i + 1) + "/" + targets.Count + "): " + t.RelPath);

                FileDist fd = AnalyzeFile(t, res.Options, cancelled);
                if (cancelled != null && cancelled()) break;
                res.Files.Add(fd);
                res.TotalBytes += fd.FileSize;
                if (!string.IsNullOrEmpty(fd.LoadError))
                {
                    res.ErrorFiles++;
                }
                else
                {
                    res.ReadableFiles++;
                    res.TotalDataRows += fd.DataRows;
                    res.TotalCols += fd.ColCount;
                    res.TotalCells += fd.TotalCells;
                    res.TotalEmptyCells += fd.EmptyCells;
                    res.TotalJmErrors += fd.JmErrors;
                    res.TotalJmWarnings += fd.JmWarnings;
                    res.AlertColCount += fd.WarnColCount + fd.CautionColCount;
                    if (fd.DupRowCount > 0) res.DupRowFileCount++;
                    for (int c = 0; c < fd.Columns.Count; c++)
                    {
                        if (!double.IsNaN(fd.Columns[c].UniqueRate)) { sumUnique += fd.Columns[c].UniqueRate; uniqCols++; }
                        if (fd.Columns[c].IsNumeric) res.NumericColCount++;
                    }
                }
                for (int a = 0; a < fd.Alerts.Count; a++)
                {
                    res.AllAlerts.Add(fd.Alerts[a]);
                    if (fd.Alerts[a].Severity >= 2) res.WarnAlertCount++; else res.CautionAlertCount++;
                }
            }

            res.OverallEmptyRate = res.TotalCells > 0 ? (double)res.TotalEmptyCells / res.TotalCells : 0.0;
            if (uniqCols > 0) res.AvgUniqueRate = sumUnique / uniqCols;

            // アラートは重要度降順、同重要度は元の順
            List<KeyValuePair<int, DistAlert>> indexed = new List<KeyValuePair<int, DistAlert>>(res.AllAlerts.Count);
            for (int i = 0; i < res.AllAlerts.Count; i++) indexed.Add(new KeyValuePair<int, DistAlert>(i, res.AllAlerts[i]));
            indexed.Sort(delegate(KeyValuePair<int, DistAlert> a, KeyValuePair<int, DistAlert> b)
            {
                int cmp = b.Value.Severity.CompareTo(a.Value.Severity);
                return cmp != 0 ? cmp : a.Key.CompareTo(b.Key);
            });
            res.AllAlerts.Clear();
            for (int i = 0; i < indexed.Count; i++) res.AllAlerts.Add(indexed[i].Value);

            return res;
        }
    }

    public static class SafeFile
    {
        static string AccessRules(string path)
        {
            var acl = new FileInfo(path).GetAccessControl();
            return acl.GetSecurityDescriptorSddlForm(System.Security.AccessControl.AccessControlSections.All);
        }

        public static void Replace(string temp, string target)
        {
            try { File.Replace(temp, target, null); }
            catch (UnauthorizedAccessException)
            {
                // Windows では権限の再適用だけが拒否される場合がある。レポートと同じく、
                // 既に所有者・グループ・アクセス規則が一致する通常ファイルに限り再試行する。
                const FileAttributes excluded = FileAttributes.ReadOnly | FileAttributes.ReparsePoint | FileAttributes.Encrypted;
                if ((File.GetAttributes(target) & excluded) != 0 || (File.GetAttributes(temp) & excluded) != 0) throw;
                string rules = AccessRules(target);
                if (String.IsNullOrEmpty(rules) || rules != AccessRules(temp)) throw;
                File.Replace(temp, target, null, true);
            }
        }
    }

    // ==================================================================
    //  OpenXML (.xlsx) 生成エンジン（Meiryo UI・モノトーン・ネイビー・バーガンディ）
    // ==================================================================
    public static class XlsxPalette
    {
        public const string FontName = "Meiryo UI";
        public const string Text = "333333";       // 濃いグレー（標準文字色）
        public const string Accent = "1A2B4C";     // ミッドナイトネイビー（アクセント）
        public const string Warn = "800020";       // バーガンディ（警告・注意文字色）
        public const string White = "FFFFFF";
        public const string Fill = "F2F2F2";       // 見出し・KVキー・KPIカード・合計行
        public const string Zebra = "F7F7F7";      // 表の偶数行（ゼブラ）
        public const string Sub = "EBEBEB";        // サブ見出し・小計
        public const string Line = "C8C8C8";       // モノトーン罫線
        public const string HdrLine = "4A5A78";    // ヘッダ内区切り線
        public const string BarNavy = "8D99AE";    // 分布比率データバー（モノトーン調ネイビー）
        public const string BarWarn = "B3868F";    // 空白率・警告データバー（落ち着いたバーガンディ）
        public const string ChartGray1 = "595959";
        public const string ChartGray2 = "8C8C8C";
        public const string TabSub = "595959";
        public const string TabSub2 = "8C8C8C";
    }

    sealed class XlsxStyleDef
    {
        public double Size = 10.0;
        public bool Bold;
        public bool Italic;
        public bool Underline;
        public string Color = XlsxPalette.Text;
        public string Fill;
        public string Border = "none";
        public string NumFmt;
        public string HAlign;
        public string VAlign = "center";
        public bool Wrap;
        public int Indent;
    }

    sealed class XlsxStyleTable
    {
        static readonly Dictionary<string, string> NumFmtMap = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            { "int", "#,##0" },
            { "d1", "#,##0.0" },
            { "d2", "#,##0.00" },
            { "d3", "0.000" },
            { "pct1", "0.0%" },
            { "pct", "0.00%" },
            { "dt", "yyyy/mm/dd hh:mm:ss" },
            { "txt", "@" }
        };

        readonly Dictionary<string, XlsxStyleDef> resolved = new Dictionary<string, XlsxStyleDef>(StringComparer.Ordinal);
        readonly List<string> fonts = new List<string>();
        readonly Dictionary<string, int> fontIx = new Dictionary<string, int>(StringComparer.Ordinal);
        readonly List<string> fills = new List<string>();
        readonly Dictionary<string, int> fillIx = new Dictionary<string, int>(StringComparer.Ordinal);
        readonly List<string> borders = new List<string>();
        readonly Dictionary<string, int> borderIx = new Dictionary<string, int>(StringComparer.Ordinal);
        readonly List<string> numFmts = new List<string>();
        readonly Dictionary<string, int> numFmtIx = new Dictionary<string, int>(StringComparer.Ordinal);
        readonly List<string> xfs = new List<string>();
        readonly Dictionary<string, int> xfIx = new Dictionary<string, int>(StringComparer.Ordinal);

        public XlsxStyleTable()
        {
            fills.Add("<fill><patternFill patternType=\"none\"/></fill>");
            fills.Add("<fill><patternFill patternType=\"gray125\"/></fill>");
            GetXfIndex("n");
        }

        public XlsxStyleDef Resolve(string name)
        {
            XlsxStyleDef cached;
            if (resolved.TryGetValue(name, out cached)) return cached;
            string[] t = (name ?? "n").Split('.');
            XlsxStyleDef s = new XlsxStyleDef();
            switch (t[0])
            {
                case "td": s.Border = "thin"; break;
                case "th": s.Bold = true; s.Color = XlsxPalette.White; s.Fill = XlsxPalette.Accent; s.Border = "th"; s.HAlign = "center"; s.Wrap = true; break;
                case "tot": s.Bold = true; s.Fill = XlsxPalette.Fill; s.Border = "tot"; break;
                case "sub": s.Bold = true; s.Fill = XlsxPalette.Sub; s.Border = "thin"; break;
                case "kvk": s.Bold = true; s.Fill = XlsxPalette.Fill; s.Border = "thin"; s.Wrap = true; break;
                case "kvv": s.Border = "thin"; s.Wrap = true; break;
                case "title": s.Size = 18.0; s.Bold = true; s.Color = XlsxPalette.Accent; break;
                case "h2": s.Size = 12.0; s.Bold = true; s.Color = XlsxPalette.Accent; s.Border = "h2"; break;
                case "h3": s.Size = 10.5; s.Bold = true; s.Color = XlsxPalette.Accent; break;
                case "note": s.Size = 9.0; s.Wrap = true; s.VAlign = "top"; break;
                case "kpil": s.Size = 9.0; s.Fill = XlsxPalette.Fill; s.Border = "kpiTop"; s.HAlign = "center"; break;
                case "kpilw": s.Size = 9.0; s.Fill = XlsxPalette.Fill; s.Border = "kpiTopW"; s.HAlign = "center"; break;
                case "kpiv": s.Size = 16.0; s.Bold = true; s.Color = XlsxPalette.Accent; s.Fill = XlsxPalette.Fill; s.Border = "kpiMid"; s.HAlign = "center"; break;
                case "kpiu": s.Size = 9.0; s.Fill = XlsxPalette.Fill; s.Border = "kpiBot"; s.HAlign = "center"; s.Wrap = true; break;
                case "vok": s.Size = 20.0; s.Bold = true; s.Color = XlsxPalette.White; s.Fill = XlsxPalette.Accent; s.Border = "vok"; s.HAlign = "center"; break;
                case "vng": s.Size = 20.0; s.Bold = true; s.Color = XlsxPalette.Warn; s.Fill = XlsxPalette.Fill; s.Border = "vng"; s.HAlign = "center"; break;
                case "vtx": s.Wrap = true; s.Border = "thin"; break;
                case "link": s.Underline = true; s.Color = XlsxPalette.Accent; break;
            }
            for (int k = 1; k < t.Length; k++)
            {
                string m = t[k];
                string nf;
                if (NumFmtMap.TryGetValue(m, out nf)) { s.NumFmt = nf; continue; }
                switch (m)
                {
                    case "l": s.HAlign = "left"; break;
                    case "c": s.HAlign = "center"; break;
                    case "r": s.HAlign = "right"; break;
                    case "top": s.VAlign = "top"; break;
                    case "wrap": s.Wrap = true; break;
                    case "w": s.Color = XlsxPalette.Warn; break;
                    case "wb": s.Color = XlsxPalette.Warn; s.Bold = true; break;
                    case "b": s.Bold = true; break;
                    case "nv": s.Color = XlsxPalette.Accent; break;
                    case "nvb": s.Color = XlsxPalette.Accent; s.Bold = true; break;
                    case "wh": s.Color = XlsxPalette.White; break;
                    case "i": s.Italic = true; break;
                    case "z": if (s.Fill == null) s.Fill = XlsxPalette.Zebra; break;
                    case "g": s.Fill = XlsxPalette.Fill; break;
                    case "s9": s.Size = 9.0; break;
                    case "s11": s.Size = 11.0; break;
                    case "s12": s.Size = 12.0; break;
                    case "s14": s.Size = 14.0; break;
                    case "s16": s.Size = 16.0; break;
                    case "ind1": s.Indent = 1; break;
                    case "link": s.Underline = true; s.Color = XlsxPalette.Accent; break;
                    case "nb": s.Border = "none"; break;
                    case "bb": s.Border = "bottom"; break;
                }
            }
            if (s.Indent > 0 && s.HAlign == null) s.HAlign = "left";
            resolved[name] = s;
            return s;
        }

        static string BorderXml(string kind)
        {
            string l = XlsxPalette.Line;
            string leftS = null, leftC = null, rightS = null, rightC = null, topS = null, topC = null, botS = null, botC = null;
            switch (kind)
            {
                case "thin":
                    leftS = rightS = topS = botS = "thin"; leftC = rightC = topC = botC = l; break;
                case "th":
                    leftS = rightS = "thin"; leftC = rightC = XlsxPalette.HdrLine;
                    topS = botS = "thin"; topC = botC = XlsxPalette.Accent; break;
                case "tot":
                    leftS = rightS = botS = "thin"; leftC = rightC = botC = l;
                    topS = "medium"; topC = XlsxPalette.Accent; break;
                case "h2":
                    botS = "medium"; botC = XlsxPalette.Accent; break;
                case "bottom":
                    botS = "thin"; botC = l; break;
                case "kpiTop":
                    leftS = rightS = "thin"; leftC = rightC = l; topS = "medium"; topC = XlsxPalette.Accent; break;
                case "kpiTopW":
                    leftS = rightS = "thin"; leftC = rightC = l; topS = "medium"; topC = XlsxPalette.Warn; break;
                case "kpiMid":
                    leftS = rightS = "thin"; leftC = rightC = l; break;
                case "kpiBot":
                    leftS = rightS = botS = "thin"; leftC = rightC = botC = l; break;
                case "vok":
                    leftS = rightS = topS = botS = "medium"; leftC = rightC = topC = botC = XlsxPalette.Accent; break;
                case "vng":
                    leftS = rightS = topS = botS = "medium"; leftC = rightC = topC = botC = XlsxPalette.Warn; break;
            }
            StringBuilder sb = new StringBuilder("<border>");
            AppendSide(sb, "left", leftS, leftC);
            AppendSide(sb, "right", rightS, rightC);
            AppendSide(sb, "top", topS, topC);
            AppendSide(sb, "bottom", botS, botC);
            sb.Append("<diagonal/></border>");
            return sb.ToString();
        }

        static void AppendSide(StringBuilder sb, string side, string style, string color)
        {
            if (style != null) sb.Append("<").Append(side).Append(" style=\"").Append(style).Append("\"><color rgb=\"FF").Append(color).Append("\"/></").Append(side).Append(">");
            else sb.Append("<").Append(side).Append("/>");
        }

        public int GetXfIndex(string name)
        {
            int idx;
            if (xfIx.TryGetValue(name, out idx)) return idx;
            XlsxStyleDef s = Resolve(name);
            string fk = string.Format(CultureInfo.InvariantCulture, "{0}|{1}|{2}|{3}|{4}", s.Size, s.Bold, s.Italic, s.Underline, s.Color);
            int fId;
            if (!fontIx.TryGetValue(fk, out fId))
            {
                StringBuilder fx = new StringBuilder("<font>");
                if (s.Bold) fx.Append("<b/>");
                if (s.Italic) fx.Append("<i/>");
                if (s.Underline) fx.Append("<u/>");
                fx.Append("<sz val=\"").Append(s.Size.ToString(CultureInfo.InvariantCulture))
                  .Append("\"/><color rgb=\"FF").Append(s.Color)
                  .Append("\"/><name val=\"").Append(XlsxPalette.FontName)
                  .Append("\"/><family val=\"3\"/><charset val=\"128\"/></font>");
                fId = fonts.Count;
                fontIx[fk] = fId;
                fonts.Add(fx.ToString());
            }
            int fillId = 0;
            if (s.Fill != null)
            {
                if (!fillIx.TryGetValue(s.Fill, out fillId))
                {
                    fillId = fills.Count;
                    fillIx[s.Fill] = fillId;
                    fills.Add("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF" + s.Fill + "\"/><bgColor indexed=\"64\"/></patternFill></fill>");
                }
            }
            int bId;
            if (!borderIx.TryGetValue(s.Border, out bId))
            {
                bId = borders.Count;
                borderIx[s.Border] = bId;
                borders.Add(BorderXml(s.Border));
            }
            int numId = 0;
            if (s.NumFmt != null)
            {
                if (!numFmtIx.TryGetValue(s.NumFmt, out numId))
                {
                    numId = 164 + numFmts.Count;
                    numFmtIx[s.NumFmt] = numId;
                    numFmts.Add("<numFmt numFmtId=\"" + numId + "\" formatCode=\"" + XlsxBook.XEsc(s.NumFmt) + "\"/>");
                }
            }
            List<string> al = new List<string>();
            if (s.HAlign != null) al.Add("horizontal=\"" + s.HAlign + "\"");
            if (s.VAlign != null) al.Add("vertical=\"" + s.VAlign + "\"");
            if (s.Wrap) al.Add("wrapText=\"1\"");
            if (s.Indent > 0) al.Add("indent=\"" + s.Indent + "\"");
            StringBuilder xf = new StringBuilder();
            xf.Append("<xf numFmtId=\"").Append(numId)
              .Append("\" fontId=\"").Append(fId)
              .Append("\" fillId=\"").Append(fillId)
              .Append("\" borderId=\"").Append(bId)
              .Append("\" xfId=\"0\"");
            if (numId != 0) xf.Append(" applyNumberFormat=\"1\"");
            xf.Append(" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\"");
            if (al.Count > 0) xf.Append(" applyAlignment=\"1\"><alignment ").Append(string.Join(" ", al.ToArray())).Append("/></xf>");
            else xf.Append("/>");
            idx = xfs.Count;
            xfIx[name] = idx;
            xfs.Add(xf.ToString());
            return idx;
        }

        public string BuildXml()
        {
            StringBuilder o = new StringBuilder();
            o.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n");
            o.Append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
            if (numFmts.Count > 0) o.Append("<numFmts count=\"").Append(numFmts.Count).Append("\">").Append(string.Join("", numFmts.ToArray())).Append("</numFmts>");
            o.Append("<fonts count=\"").Append(fonts.Count).Append("\">").Append(string.Join("", fonts.ToArray())).Append("</fonts>");
            o.Append("<fills count=\"").Append(fills.Count).Append("\">").Append(string.Join("", fills.ToArray())).Append("</fills>");
            o.Append("<borders count=\"").Append(borders.Count).Append("\">").Append(string.Join("", borders.ToArray())).Append("</borders>");
            o.Append("<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>");
            o.Append("<cellXfs count=\"").Append(xfs.Count).Append("\">").Append(string.Join("", xfs.ToArray())).Append("</cellXfs>");
            o.Append("<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>");
            o.Append("<dxfs count=\"0\"/><tableStyles count=\"0\" defaultTableStyle=\"TableStyleMedium2\" defaultPivotStyle=\"PivotStyleLight16\"/>");
            o.Append("</styleSheet>");
            return o.ToString();
        }
    }

    sealed class XlsxCell
    {
        public object Value;
        public string Style;
        public XlsxCell(object v, string st) { Value = v; Style = st; }
    }

    sealed class XlsxDataBar
    {
        public string SqRef;
        public string Color;
        public double? MaxVal;
        public XlsxDataBar(string sqRef, string color, double? maxVal) { SqRef = sqRef; Color = color; MaxVal = maxVal; }
    }

    sealed class XlsxLink
    {
        public string CellRef;
        public string TargetSheet;
        public string TargetCell;
        public string Display;
        public XlsxLink(string cellRef, string targetSheet, string targetCell, string display)
        {
            CellRef = cellRef; TargetSheet = targetSheet; TargetCell = targetCell ?? "A1"; Display = display ?? targetSheet;
        }
    }

    sealed class XlsxChartSeries
    {
        public string Name = "";
        public string NameRef = "";
        public string ValRef = "";
        public double[] Values = new double[0];
        public string Color = XlsxPalette.Accent;
    }

    sealed class XlsxChart
    {
        public string Type = "bar"; // col / bar
        public string Title = "";
        public string CatRef = "";
        public string[] Cats = new string[0];
        public List<XlsxChartSeries> Series = new List<XlsxChartSeries>();
        public string YTitle = "";
        public string XTitle = "";
        public string YFmt = "#,##0";
        public bool ShowLegend;
        public int Col1, Row1, Col2, Row2; // 0-based anchor
    }

    sealed class XlsxSheet
    {
        public string Name = "";
        public readonly Dictionary<long, XlsxCell> Cells = new Dictionary<long, XlsxCell>();
        public readonly Dictionary<int, double> ColW = new Dictionary<int, double>();
        public readonly Dictionary<int, double> RowH = new Dictionary<int, double>();
        public readonly List<int[]> Merges = new List<int[]>();
        public readonly HashSet<string> MergeKeys = new HashSet<string>(StringComparer.Ordinal);
        public readonly Dictionary<long, int> MergeW = new Dictionary<long, int>();
        public readonly HashSet<long> MergeSkip = new HashSet<long>();
        public readonly List<XlsxLink> Links = new List<XlsxLink>();
        public readonly List<XlsxChart> Charts = new List<XlsxChart>();
        public readonly List<XlsxDataBar> DataBars = new List<XlsxDataBar>();
        public int FreezeRows;
        public int FreezeCols;
        public string Filter;
        public string PrintRows;
        public string TabColor;
        public int Zoom = 90;
        public int MaxRow = 1;
        public int MaxCol = 1;
        public bool Landscape = true;

        public static long Key(int r, int c) { return (long)r * 16384L + c; }

        public void SetC(int r, int c, object v, string st)
        {
            Cells[Key(r, c)] = new XlsxCell(v, st ?? "n");
            if (r > MaxRow) MaxRow = r;
            if (c > MaxCol) MaxCol = c;
        }

        public void SetM(int r1, int c1, int r2, int c2, object v, string st)
        {
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                    SetC(r, c, (r == r1 && c == c1) ? v : null, st);
            if (r2 > r1 || c2 > c1)
            {
                string mk = r1 + "," + c1 + "," + r2 + "," + c2;
                if (MergeKeys.Add(mk))
                {
                    Merges.Add(new int[] { r1, c1, r2, c2 });
                    if (r2 == r1) MergeW[Key(r1, c1)] = c2;
                    else MergeSkip.Add(Key(r1, c1));
                }
            }
        }

        public void SetW(int c, double w) { ColW[c] = w; }
        public void SetWs(int c1, params double[] widths) { for (int i = 0; i < widths.Length; i++) ColW[c1 + i] = widths[i]; }
        public double GetW(int c) { double w; return ColW.TryGetValue(c, out w) ? w : 8.09; }
        public void SetH(int r, double h) { RowH[r] = h; }

        public void SetMinW(int c1, int c2, double minW)
        {
            double tot = 0.0;
            for (int c = c1; c <= c2; c++) tot += GetW(c);
            if (tot >= minW) return;
            double add = (minW - tot) / (c2 - c1 + 1);
            for (int c = c1; c <= c2; c++) ColW[c] = GetW(c) + add;
        }

        public void AddChart(int col1, int row1, int col2, int row2, XlsxChart ch)
        {
            ch.Col1 = col1 - 1; ch.Row1 = row1 - 1; ch.Col2 = col2 - 1; ch.Row2 = row2 - 1;
            Charts.Add(ch);
            if (row2 - 1 > MaxRow) MaxRow = row2 - 1;
            if (col2 - 1 > MaxCol) MaxCol = col2 - 1;
        }
    }

    sealed class XlsxBook
    {
        public string Title = "";
        public string Creator = "";
        public readonly List<XlsxSheet> Sheets = new List<XlsxSheet>();
        readonly HashSet<string> usedSheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        static readonly Regex BadXml = new Regex("[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]");
        static readonly double[] AsciiW = BuildAsciiWidths();
        static readonly Dictionary<int, double> LineHMap = new Dictionary<int, double>
        {
            { 8, 11.4 }, { 9, 12.6 }, { 10, 14.4 }, { 11, 15.0 }, { 12, 16.2 },
            { 14, 18.6 }, { 16, 22.8 }, { 18, 24.6 }, { 20, 27.0 }, { 22, 30.0 }, { 24, 31.8 }
        };

        static double[] BuildAsciiWidths()
        {
            double[] a = new double[128];
            for (int i = 0; i < 128; i++) a[i] = 0.9;
            SetChars(a, "iljI!|.,:;`' ", 0.56);
            SetChars(a, "ft()[]{}", 0.72);
            SetChars(a, "/\"", 0.76);
            SetChars(a, "?", 0.86);
            SetChars(a, "0123456789", 0.96);
            SetChars(a, "abcdeghknopqrsuvxyz", 0.93);
            SetChars(a, "ABCDEFGHJKLNOPQRSTUVXYZ", 1.12);
            SetChars(a, "mwMW", 1.48);
            SetChars(a, "*$_\\", 1.054);
            SetChars(a, "&", 1.15);
            SetChars(a, "=<>^#+~", 1.35);
            SetChars(a, "@", 1.64);
            SetChars(a, "%", 1.74);
            SetChars(a, "-", 0.72);
            return a;
        }

        static void SetChars(double[] a, string chars, double w)
        {
            for (int i = 0; i < chars.Length; i++) a[(int)chars[i]] = w;
        }

        public static double GetCharWidth(int c)
        {
            if (c < 0x80) return AsciiW[c];
            if (c >= 0xFF61 && c <= 0xFF9F) return 0.86;
            if (c >= 0x3040 && c <= 0x30FF) return c == 0x30FB ? 0.86 : 1.3;
            if (c == 0x3001 || c == 0x3002) return 1.1;
            if (c >= 0x300C && c <= 0x300F) return 0.86;
            if (c == 0x2266 || c == 0x2267) return 1.35;
            if (c >= 0xDC00 && c <= 0xDFFF) return 0.0;
            return 1.64;
        }

        public static double GetTextWidth(string s, double sz)
        {
            if (string.IsNullOrEmpty(s)) return 0.0;
            double maxW = 0.0;
            double cur = 0.0;
            for (int i = 0; i < s.Length; i++)
            {
                char ch = s[i];
                if (ch == '\r') continue;
                if (ch == '\n') { if (cur > maxW) maxW = cur; cur = 0.0; continue; }
                cur += GetCharWidth((int)ch);
            }
            if (cur > maxW) maxW = cur;
            return maxW * sz / 10.0;
        }

        public static int GetWrapLines(string text, double width, double sz)
        {
            if (string.IsNullOrEmpty(text)) return 1;
            double usable = Math.Max(1.0, width - 0.5);
            double k = 1.05 * sz / 10.0;
            string[] paras = text.Replace("\r", "").Split('\n');
            int total = 0;
            for (int p = 0; p < paras.Length; p++)
            {
                string para = paras[p];
                int lines = 1;
                double cur = 0.0;
                double word = 0.0;
                for (int i = 0; i < para.Length; i++)
                {
                    int c = (int)para[i];
                    if (c < 0x80 && c != 0x20) { word += AsciiW[c] * k; continue; }
                    if (word > 0.0)
                    {
                        if (cur + word <= usable) cur += word;
                        else if (word <= usable) { lines++; cur = word; }
                        else { double tot = cur + word; lines += (int)Math.Floor(tot / usable); cur = tot % usable; }
                        word = 0.0;
                    }
                    if (c == 0x20) { cur += AsciiW[32] * k; continue; }
                    double w = GetCharWidth(c) * k;
                    if (cur + w <= usable) cur += w; else { lines++; cur = w; }
                }
                if (word > 0.0)
                {
                    if (cur + word <= usable) cur += word;
                    else if (word <= usable) lines++;
                    else { double tot = cur + word; lines += (int)Math.Floor(tot / usable); }
                }
                total += lines;
            }
            return total;
        }

        public static double GetLineH(double sz)
        {
            int k = (int)Math.Round(sz);
            double v;
            return LineHMap.TryGetValue(k, out v) ? v : Math.Round(sz * 1.36, 1);
        }

        public static string XEsc(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            string t = BadXml.Replace(s.Replace("\r\n", "\n").Replace("\r", "\n"), "");
            return t.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
        }

        public static string ColName(int c)
        {
            string s = "";
            while (c > 0)
            {
                int m = (c - 1) % 26;
                s = (char)(65 + m) + s;
                c = (c - 1) / 26;
            }
            return s;
        }

        public static string CRef(int r, int c) { return ColName(c) + r; }

        public static string ARef(XlsxSheet sh, int r1, int c1, int r2, int c2)
        {
            return "'" + sh.Name.Replace("'", "''") + "'!$" + ColName(c1) + "$" + r1 + ":$" + ColName(c2) + "$" + r2;
        }

        public string MakeUniqueSheetName(string desired)
        {
            string raw = desired ?? "Sheet";
            StringBuilder sb = new StringBuilder(raw.Length);
            for (int i = 0; i < raw.Length; i++)
            {
                char ch = raw[i];
                if (ch == '\\' || ch == '/' || ch == '?' || ch == '*' || ch == '[' || ch == ']' || ch == ':') sb.Append('_');
                else if (ch >= 0x20) sb.Append(ch);
            }
            string s = sb.ToString().Trim().Trim('\'');
            if (s.Length == 0) s = "Sheet";
            if (s.Length > 31) s = s.Substring(0, 31).TrimEnd('\'');
            if (s.Length == 0) s = "Sheet";
            if (usedSheetNames.Add(s)) return s;
            for (int n = 2; n < 10000; n++)
            {
                string suf = "_" + n;
                int maxBase = 31 - suf.Length;
                string cand = (s.Length > maxBase ? s.Substring(0, maxBase) : s).TrimEnd('\'') + suf;
                if (usedSheetNames.Add(cand)) return cand;
            }
            string fb = "Sheet_" + (Sheets.Count + 1);
            usedSheetNames.Add(fb);
            return fb;
        }

        public XlsxSheet AddSheet(string name)
        {
            XlsxSheet sh = new XlsxSheet();
            sh.Name = MakeUniqueSheetName(name);
            Sheets.Add(sh);
            return sh;
        }

        static string GetCellDisplayText(object v, XlsxStyleDef s)
        {
            if (v == null) return "";
            string str = v as string;
            if (str != null) return str;
            if (v is DateTime) return "2026/01/01 00:00:00";
            double d = Convert.ToDouble(v, CultureInfo.InvariantCulture);
            if (s.NumFmt == "0.0%") return (d * 100.0).ToString("0.0", CultureInfo.InvariantCulture) + "%";
            if (s.NumFmt == "0.00%") return (d * 100.0).ToString("0.00", CultureInfo.InvariantCulture) + "%";
            if (s.NumFmt == "#,##0") return d.ToString("#,##0", CultureInfo.InvariantCulture);
            if (s.NumFmt != null) return d.ToString("#,##0.00", CultureInfo.InvariantCulture);
            return d.ToString(CultureInfo.InvariantCulture);
        }

        static Dictionary<int, double> ComputeRowHeights(XlsxSheet sh, XlsxStyleTable styles)
        {
            Dictionary<int, double> need = new Dictionary<int, double>();
            foreach (KeyValuePair<long, XlsxCell> kv in sh.Cells)
            {
                long key = kv.Key;
                int r = (int)(key / 16384L);
                if (sh.RowH.ContainsKey(r)) continue;
                if (sh.MergeSkip.Contains(key)) continue;
                int c = (int)(key % 16384L);
                XlsxCell cell = kv.Value;
                XlsxStyleDef s = styles.Resolve(cell.Style);
                double lh = GetLineH(s.Size);
                double h = 18.0; // 標準行の快適な余白（Meiryo UI 10pt）
                if (cell.Style.StartsWith("th", StringComparison.Ordinal)) h = 24.0;
                if (s.Wrap && cell.Value != null)
                {
                    double w = sh.GetW(c);
                    int mc2;
                    if (sh.MergeW.TryGetValue(key, out mc2))
                    {
                        w = 0.0;
                        for (int k = c; k <= mc2; k++) w += sh.GetW(k);
                    }
                    int lines = GetWrapLines(GetCellDisplayText(cell.Value, s), w, s.Size);
                    double wh = lines * lh + (lines > 1 ? 5.0 : 3.6);
                    if (wh > h) h = wh;
                }
                else if (s.Size > 10.5)
                {
                    double sh2 = lh + 4.0;
                    if (sh2 > h) h = sh2;
                }
                double cur;
                if (!need.TryGetValue(r, out cur) || cur < h) need[r] = h;
            }
            foreach (KeyValuePair<int, double> kv in sh.RowH) need[kv.Key] = kv.Value;
            return need;
        }

        sealed class Sst
        {
            public readonly Dictionary<string, int> Map = new Dictionary<string, int>(StringComparer.Ordinal);
            public readonly List<string> Items = new List<string>();
            public int Refs;
            public int Index(string s)
            {
                Refs++;
                int i;
                if (Map.TryGetValue(s, out i)) return i;
                i = Items.Count;
                Map[s] = i;
                Items.Add(s);
                return i;
            }
        }

        static string BuildSheetXml(XlsxSheet sh, Sst sst, XlsxStyleTable styles, bool selected, bool hasDrawing)
        {
            StringBuilder o = new StringBuilder(16384);
            o.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n");
            o.Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
            o.Append("<sheetPr>");
            if (!string.IsNullOrEmpty(sh.TabColor)) o.Append("<tabColor rgb=\"FF").Append(sh.TabColor).Append("\"/>");
            o.Append("<pageSetUpPr fitToPage=\"1\"/></sheetPr>");
            o.Append("<dimension ref=\"A1:").Append(CRef(sh.MaxRow, sh.MaxCol)).Append("\"/>");
            o.Append("<sheetViews><sheetView showGridLines=\"0\"").Append(selected ? " tabSelected=\"1\"" : "")
             .Append(" zoomScale=\"").Append(sh.Zoom).Append("\" zoomScaleNormal=\"").Append(sh.Zoom).Append("\" workbookViewId=\"0\">");
            if (sh.FreezeRows > 0 || sh.FreezeCols > 0)
            {
                string tl = CRef(sh.FreezeRows + 1, sh.FreezeCols + 1);
                if (sh.FreezeRows > 0 && sh.FreezeCols > 0)
                {
                    o.Append("<pane xSplit=\"").Append(sh.FreezeCols).Append("\" ySplit=\"").Append(sh.FreezeRows)
                     .Append("\" topLeftCell=\"").Append(tl).Append("\" activePane=\"bottomRight\" state=\"frozen\"/>");
                    o.Append("<selection pane=\"topRight\"/><selection pane=\"bottomLeft\"/><selection pane=\"bottomRight\" activeCell=\"").Append(tl).Append("\" sqref=\"").Append(tl).Append("\"/>");
                }
                else if (sh.FreezeRows > 0)
                {
                    o.Append("<pane ySplit=\"").Append(sh.FreezeRows).Append("\" topLeftCell=\"").Append(tl).Append("\" activePane=\"bottomLeft\" state=\"frozen\"/>");
                    o.Append("<selection pane=\"bottomLeft\" activeCell=\"").Append(tl).Append("\" sqref=\"").Append(tl).Append("\"/>");
                }
                else
                {
                    o.Append("<pane xSplit=\"").Append(sh.FreezeCols).Append("\" topLeftCell=\"").Append(tl).Append("\" activePane=\"topRight\" state=\"frozen\"/>");
                    o.Append("<selection pane=\"topRight\" activeCell=\"").Append(tl).Append("\" sqref=\"").Append(tl).Append("\"/>");
                }
            }
            else
            {
                o.Append("<selection activeCell=\"A1\" sqref=\"A1\"/>");
            }
            o.Append("</sheetView></sheetViews>");
            o.Append("<sheetFormatPr defaultRowHeight=\"16.5\"/>");
            if (sh.ColW.Count > 0)
            {
                o.Append("<cols>");
                List<int> cols = new List<int>(sh.ColW.Keys);
                cols.Sort();
                for (int i = 0; i < cols.Count; i++)
                {
                    int c = cols[i];
                    o.Append("<col min=\"").Append(c).Append("\" max=\"").Append(c).Append("\" width=\"")
                     .Append(sh.ColW[c].ToString("0.##", CultureInfo.InvariantCulture)).Append("\" customWidth=\"1\"/>");
                }
                o.Append("</cols>");
            }

            o.Append("<sheetData>");
            List<long> keys = new List<long>(sh.Cells.Keys);
            keys.Sort();
            Dictionary<int, double> heights = ComputeRowHeights(sh, styles);
            List<int> hrows = new List<int>(heights.Keys);
            hrows.Sort();
            int hi = 0;
            int curRow = -1;
            for (int ki = 0; ki < keys.Count; ki++)
            {
                long k = keys[ki];
                int r = (int)(k / 16384L);
                if (r != curRow)
                {
                    if (curRow >= 0) o.Append("</row>");
                    while (hi < hrows.Count && hrows[hi] < r)
                    {
                        int hr = hrows[hi++];
                        o.Append("<row r=\"").Append(hr).Append("\" ht=\"").Append(Math.Min(409.0, heights[hr]).ToString("0.0", CultureInfo.InvariantCulture)).Append("\" customHeight=\"1\"/>");
                    }
                    o.Append("<row r=\"").Append(r).Append("\"");
                    if (hi < hrows.Count && hrows[hi] == r)
                    {
                        o.Append(" ht=\"").Append(Math.Min(409.0, heights[r]).ToString("0.0", CultureInfo.InvariantCulture)).Append("\" customHeight=\"1\"");
                        hi++;
                    }
                    o.Append(">");
                    curRow = r;
                }
                int c = (int)(k % 16384L);
                XlsxCell cell = sh.Cells[k];
                int xf = styles.GetXfIndex(cell.Style);
                string cref = CRef(r, c);
                object v = cell.Value;
                if (v == null || (v is string && ((string)v).Length == 0))
                {
                    o.Append("<c r=\"").Append(cref).Append("\" s=\"").Append(xf).Append("\"/>");
                }
                else if (v is string)
                {
                    string txt = (string)v;
                    if (txt.Length > 32000) txt = txt.Substring(0, 32000) + "…";
                    o.Append("<c r=\"").Append(cref).Append("\" s=\"").Append(xf).Append("\" t=\"s\"><v>").Append(sst.Index(txt)).Append("</v></c>");
                }
                else if (v is bool)
                {
                    o.Append("<c r=\"").Append(cref).Append("\" s=\"").Append(xf).Append("\" t=\"b\"><v>").Append(((bool)v) ? "1" : "0").Append("</v></c>");
                }
                else
                {
                    double d = (v is DateTime) ? ((DateTime)v).ToOADate() : Convert.ToDouble(v, CultureInfo.InvariantCulture);
                    if (double.IsNaN(d) || double.IsInfinity(d))
                        o.Append("<c r=\"").Append(cref).Append("\" s=\"").Append(xf).Append("\"/>");
                    else
                        o.Append("<c r=\"").Append(cref).Append("\" s=\"").Append(xf).Append("\"><v>").Append(d.ToString("R", CultureInfo.InvariantCulture)).Append("</v></c>");
                }
            }
            if (curRow >= 0) o.Append("</row>");
            while (hi < hrows.Count)
            {
                int hr = hrows[hi++];
                o.Append("<row r=\"").Append(hr).Append("\" ht=\"").Append(Math.Min(409.0, heights[hr]).ToString("0.0", CultureInfo.InvariantCulture)).Append("\" customHeight=\"1\"/>");
            }
            o.Append("</sheetData>");

            if (!string.IsNullOrEmpty(sh.Filter))
                o.Append("<autoFilter ref=\"").Append(sh.Filter).Append("\"/>");

            if (sh.Merges.Count > 0)
            {
                HashSet<long> covered = new HashSet<long>();
                List<int[]> okMerges = new List<int[]>();
                for (int i = 0; i < sh.Merges.Count; i++)
                {
                    int[] m = sh.Merges[i];
                    bool hit = false;
                    for (int mr = m[0]; mr <= m[2] && !hit; mr++)
                        for (int mc = m[1]; mc <= m[3]; mc++)
                            if (covered.Contains(XlsxSheet.Key(mr, mc))) { hit = true; break; }
                    if (hit) continue;
                    for (int mr = m[0]; mr <= m[2]; mr++)
                        for (int mc = m[1]; mc <= m[3]; mc++)
                            covered.Add(XlsxSheet.Key(mr, mc));
                    okMerges.Add(m);
                }
                if (okMerges.Count > 0)
                {
                    o.Append("<mergeCells count=\"").Append(okMerges.Count).Append("\">");
                    for (int i = 0; i < okMerges.Count; i++)
                    {
                        int[] m = okMerges[i];
                        o.Append("<mergeCell ref=\"").Append(CRef(m[0], m[1])).Append(":").Append(CRef(m[2], m[3])).Append("\"/>");
                    }
                    o.Append("</mergeCells>");
                }
            }

            int prio = 1;
            for (int i = 0; i < sh.DataBars.Count; i++)
            {
                XlsxDataBar db = sh.DataBars[i];
                string maxVo = db.MaxVal.HasValue
                    ? ("<cfvo type=\"num\" val=\"" + db.MaxVal.Value.ToString("R", CultureInfo.InvariantCulture) + "\"/>")
                    : "<cfvo type=\"max\"/>";
                o.Append("<conditionalFormatting sqref=\"").Append(db.SqRef)
                 .Append("\"><cfRule type=\"dataBar\" priority=\"").Append(prio++)
                 .Append("\"><dataBar><cfvo type=\"num\" val=\"0\"/>").Append(maxVo)
                 .Append("<color rgb=\"FF").Append(db.Color).Append("\"/></dataBar></cfRule></conditionalFormatting>");
            }

            if (sh.Links.Count > 0)
            {
                o.Append("<hyperlinks>");
                for (int i = 0; i < sh.Links.Count; i++)
                {
                    XlsxLink l = sh.Links[i];
                    string loc = "'" + l.TargetSheet.Replace("'", "''") + "'!" + l.TargetCell;
                    o.Append("<hyperlink ref=\"").Append(l.CellRef).Append("\" location=\"").Append(XEsc(loc)).Append("\" display=\"").Append(XEsc(l.Display)).Append("\"/>");
                }
                o.Append("</hyperlinks>");
            }

            o.Append("<pageMargins left=\"0.4\" right=\"0.4\" top=\"0.55\" bottom=\"0.55\" header=\"0.25\" footer=\"0.25\"/>");
            o.Append("<pageSetup paperSize=\"9\" orientation=\"").Append(sh.Landscape ? "landscape" : "portrait").Append("\" fitToWidth=\"1\" fitToHeight=\"0\"/>");
            o.Append("<headerFooter><oddFooter>&amp;L&amp;9 ").Append(XEsc(sh.Name.Replace("&", "&&"))).Append("&amp;R&amp;9 &amp;P / &amp;N</oddFooter></headerFooter>");
            if (hasDrawing) o.Append("<drawing r:id=\"rId1\"/>");
            o.Append("</worksheet>");
            return o.ToString();
        }

        static string ChartTextXml(int sz, string color, bool bold)
        {
            return "<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz=\"" + sz + "\"" + (bold ? " b=\"1\"" : "") + "><a:solidFill><a:srgbClr val=\"" + color + "\"/></a:solidFill>" +
                "<a:latin typeface=\"" + XlsxPalette.FontName + "\"/><a:ea typeface=\"" + XlsxPalette.FontName + "\"/><a:cs typeface=\"" + XlsxPalette.FontName + "\"/></a:defRPr></a:pPr><a:endParaRPr lang=\"ja-JP\"/></a:p></c:txPr>";
        }

        static string ChartTitleXml(string text, int sz, string color)
        {
            return "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz=\"" + sz + "\" b=\"1\"><a:solidFill><a:srgbClr val=\"" + color + "\"/></a:solidFill>" +
                "<a:latin typeface=\"" + XlsxPalette.FontName + "\"/><a:ea typeface=\"" + XlsxPalette.FontName + "\"/></a:defRPr></a:pPr><a:r><a:rPr lang=\"ja-JP\" sz=\"" + sz + "\" b=\"1\"><a:solidFill><a:srgbClr val=\"" + color + "\"/></a:solidFill>" +
                "<a:latin typeface=\"" + XlsxPalette.FontName + "\"/><a:ea typeface=\"" + XlsxPalette.FontName + "\"/></a:rPr><a:t>" + XEsc(text) + "</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title>";
        }

        static string ChartStrCacheXml(string[] vals)
        {
            StringBuilder o = new StringBuilder();
            o.Append("<c:strCache><c:ptCount val=\"").Append(vals.Length).Append("\"/>");
            for (int i = 0; i < vals.Length; i++)
                o.Append("<c:pt idx=\"").Append(i).Append("\"><c:v>").Append(XEsc(vals[i] ?? "")).Append("</c:v></c:pt>");
            o.Append("</c:strCache>");
            return o.ToString();
        }

        static string ChartNumCacheXml(double[] vals, string fmt)
        {
            StringBuilder o = new StringBuilder();
            o.Append("<c:numCache><c:formatCode>").Append(XEsc(fmt)).Append("</c:formatCode><c:ptCount val=\"").Append(vals.Length).Append("\"/>");
            for (int i = 0; i < vals.Length; i++)
            {
                double d = vals[i];
                if (!double.IsNaN(d) && !double.IsInfinity(d))
                    o.Append("<c:pt idx=\"").Append(i).Append("\"><c:v>").Append(d.ToString("R", CultureInfo.InvariantCulture)).Append("</c:v></c:pt>");
            }
            o.Append("</c:numCache>");
            return o.ToString();
        }

        static string BuildChartXml(XlsxChart ch)
        {
            StringBuilder o = new StringBuilder();
            o.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n");
            o.Append("<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
            o.Append("<c:date1904 val=\"0\"/><c:lang val=\"ja-JP\"/><c:roundedCorners val=\"0\"/><c:chart>");
            o.Append(ChartTitleXml(ch.Title, 1050, XlsxPalette.Accent));
            o.Append("<c:autoTitleDeleted val=\"0\"/><c:plotArea><c:layout/>");
            string dir = (ch.Type == "bar") ? "bar" : "col";
            o.Append("<c:barChart><c:barDir val=\"").Append(dir).Append("\"/><c:grouping val=\"clustered\"/><c:varyColors val=\"0\"/>");
            for (int i = 0; i < ch.Series.Count; i++)
            {
                XlsxChartSeries s = ch.Series[i];
                o.Append("<c:ser><c:idx val=\"").Append(i).Append("\"/><c:order val=\"").Append(i).Append("\"/>");
                if (!string.IsNullOrEmpty(s.NameRef))
                    o.Append("<c:tx><c:strRef><c:f>").Append(XEsc(s.NameRef)).Append("</c:f>").Append(ChartStrCacheXml(new string[] { s.Name })).Append("</c:strRef></c:tx>");
                else
                    o.Append("<c:tx><c:v>").Append(XEsc(s.Name)).Append("</c:v></c:tx>");
                o.Append("<c:spPr><a:solidFill><a:srgbClr val=\"").Append(s.Color).Append("\"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr><c:invertIfNegative val=\"0\"/>");
                o.Append("<c:cat><c:strRef><c:f>").Append(XEsc(ch.CatRef)).Append("</c:f>").Append(ChartStrCacheXml(ch.Cats)).Append("</c:strRef></c:cat>");
                o.Append("<c:val><c:numRef><c:f>").Append(XEsc(s.ValRef)).Append("</c:f>").Append(ChartNumCacheXml(s.Values, ch.YFmt)).Append("</c:numRef></c:val>");
                o.Append("</c:ser>");
            }
            o.Append("<c:gapWidth val=\"65\"/><c:axId val=\"500000001\"/><c:axId val=\"500000002\"/></c:barChart>");

            string catPos = (dir == "bar") ? "l" : "b";
            string valPos = (dir == "bar") ? "b" : "l";
            string orient = (dir == "bar") ? "maxMin" : "minMax";
            string axLine = "<c:spPr><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"BFBFBF\"/></a:solidFill></a:ln></c:spPr>";
            o.Append("<c:catAx><c:axId val=\"500000001\"/><c:scaling><c:orientation val=\"").Append(orient).Append("\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"").Append(catPos).Append("\"/>");
            if (!string.IsNullOrEmpty(ch.XTitle)) o.Append(ChartTitleXml(ch.XTitle, 900, XlsxPalette.Text));
            o.Append("<c:numFmt formatCode=\"General\" sourceLinked=\"0\"/><c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"low\"/>").Append(axLine);
            o.Append(ChartTextXml(800, XlsxPalette.Text, false));
            o.Append("<c:crossAx val=\"500000002\"/><c:crosses val=\"autoZero\"/><c:auto val=\"0\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/><c:noMultiLvlLbl val=\"0\"/></c:catAx>");

            o.Append("<c:valAx><c:axId val=\"500000002\"/><c:scaling><c:orientation val=\"minMax\"/><c:min val=\"0\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"").Append(valPos).Append("\"/>");
            o.Append("<c:majorGridlines><c:spPr><a:ln w=\"6350\"><a:solidFill><a:srgbClr val=\"E3E3E3\"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>");
            if (!string.IsNullOrEmpty(ch.YTitle)) o.Append(ChartTitleXml(ch.YTitle, 900, XlsxPalette.Text));
            o.Append("<c:numFmt formatCode=\"").Append(XEsc(ch.YFmt)).Append("\" sourceLinked=\"0\"/><c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"nextTo\"/>");
            o.Append("<c:spPr><a:ln w=\"9525\"><a:noFill/></a:ln></c:spPr>");
            o.Append(ChartTextXml(800, XlsxPalette.Text, false));
            o.Append("<c:crossAx val=\"500000001\"/><c:crosses val=\"autoZero\"/><c:crossBetween val=\"between\"/></c:valAx>");
            o.Append("<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>");
            if (ch.Series.Count > 1 || ch.ShowLegend)
                o.Append("<c:legend><c:legendPos val=\"b\"/><c:overlay val=\"0\"/>").Append(ChartTextXml(800, XlsxPalette.Text, false)).Append("</c:legend>");
            o.Append("<c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"gap\"/></c:chart>");
            o.Append("<c:spPr><a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"D9D9D9\"/></a:solidFill></a:ln></c:spPr>");
            o.Append(ChartTextXml(900, XlsxPalette.Text, false));
            o.Append("</c:chartSpace>");
            return o.ToString();
        }

        static string BuildDrawingXml(XlsxSheet sh)
        {
            StringBuilder o = new StringBuilder();
            o.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n");
            o.Append("<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">");
            for (int i = 0; i < sh.Charts.Count; i++)
            {
                XlsxChart ch = sh.Charts[i];
                int rId = i + 1;
                o.Append("<xdr:twoCellAnchor editAs=\"oneCell\"><xdr:from><xdr:col>").Append(ch.Col1).Append("</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>").Append(ch.Row1).Append("</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>");
                o.Append("<xdr:to><xdr:col>").Append(ch.Col2).Append("</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>").Append(ch.Row2).Append("</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>");
                o.Append("<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"").Append(rId + 1).Append("\" name=\"").Append(XEsc("グラフ " + rId)).Append("\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>");
                o.Append("<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">");
                o.Append("<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId").Append(rId).Append("\"/>");
                o.Append("</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>");
            }
            o.Append("</xdr:wsDr>");
            return o.ToString();
        }

        public byte[] BuildBytes()
        {
            XlsxStyleTable styles = new XlsxStyleTable();
            Sst sst = new Sst();
            List<KeyValuePair<string, string>> parts = new List<KeyValuePair<string, string>>();
            StringBuilder ct = new StringBuilder();
            ct.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n");
            ct.Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
            ct.Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>");
            ct.Append("<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");

            int chartNo = 1;
            int drawNo = 1;
            List<string> defNames = new List<string>();
            for (int i = 0; i < Sheets.Count; i++)
            {
                XlsxSheet sh = Sheets[i];
                bool hasDrawing = sh.Charts.Count > 0;
                int sNum = i + 1;
                parts.Add(new KeyValuePair<string, string>("xl/worksheets/sheet" + sNum + ".xml", BuildSheetXml(sh, sst, styles, i == 0, hasDrawing)));
                ct.Append("<Override PartName=\"/xl/worksheets/sheet").Append(sNum).Append(".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
                if (hasDrawing)
                {
                    parts.Add(new KeyValuePair<string, string>("xl/worksheets/_rels/sheet" + sNum + ".xml.rels",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing" + drawNo + ".xml\"/></Relationships>"));
                    parts.Add(new KeyValuePair<string, string>("xl/drawings/drawing" + drawNo + ".xml", BuildDrawingXml(sh)));
                    ct.Append("<Override PartName=\"/xl/drawings/drawing").Append(drawNo).Append(".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>");
                    StringBuilder rel = new StringBuilder();
                    rel.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
                    for (int k = 0; k < sh.Charts.Count; k++)
                    {
                        rel.Append("<Relationship Id=\"rId").Append(k + 1).Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart").Append(chartNo).Append(".xml\"/>");
                        parts.Add(new KeyValuePair<string, string>("xl/charts/chart" + chartNo + ".xml", BuildChartXml(sh.Charts[k])));
                        ct.Append("<Override PartName=\"/xl/charts/chart").Append(chartNo).Append(".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chart+xml\"/>");
                        chartNo++;
                    }
                    rel.Append("</Relationships>");
                    parts.Add(new KeyValuePair<string, string>("xl/drawings/_rels/drawing" + drawNo + ".xml.rels", rel.ToString()));
                    drawNo++;
                }
                if (!string.IsNullOrEmpty(sh.PrintRows))
                {
                    defNames.Add("<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"" + i + "\">" + XEsc("'" + sh.Name.Replace("'", "''") + "'!" + sh.PrintRows) + "</definedName>");
                }
                if (!string.IsNullOrEmpty(sh.Filter))
                {
                    string[] fr = sh.Filter.Split(':');
                    if (fr.Length == 2)
                    {
                        string abs = "$" + Regex.Replace(fr[0], "([A-Z]+)([0-9]+)", "$1$$$2") + ":$" + Regex.Replace(fr[1], "([A-Z]+)([0-9]+)", "$1$$$2");
                        defNames.Add("<definedName name=\"_xlnm._FilterDatabase\" localSheetId=\"" + i + "\" hidden=\"1\">" + XEsc("'" + sh.Name.Replace("'", "''") + "'!" + abs) + "</definedName>");
                    }
                }
            }

            ct.Append("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
            ct.Append("<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>");
            ct.Append("<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/>");
            ct.Append("<Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.extended-properties+xml\"/>");
            ct.Append("</Types>");

            StringBuilder sbSst = new StringBuilder();
            sbSst.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"").Append(sst.Refs).Append("\" uniqueCount=\"").Append(sst.Items.Count).Append("\">");
            for (int i = 0; i < sst.Items.Count; i++)
            {
                string x = XEsc(sst.Items[i]);
                if (x.Length > 0 && (char.IsWhiteSpace(x[0]) || char.IsWhiteSpace(x[x.Length - 1]) || x.IndexOf('\n') >= 0))
                    sbSst.Append("<si><t xml:space=\"preserve\">").Append(x).Append("</t></si>");
                else
                    sbSst.Append("<si><t>").Append(x).Append("</t></si>");
            }
            sbSst.Append("</sst>");

            StringBuilder wb = new StringBuilder();
            wb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n");
            wb.Append("<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
            wb.Append("<workbookPr/><bookViews><workbookView xWindow=\"0\" yWindow=\"0\" windowWidth=\"28800\" windowHeight=\"15600\" activeTab=\"0\"/></bookViews><sheets>");
            for (int i = 0; i < Sheets.Count; i++)
                wb.Append("<sheet name=\"").Append(XEsc(Sheets[i].Name)).Append("\" sheetId=\"").Append(i + 1).Append("\" r:id=\"rId").Append(i + 1).Append("\"/>");
            wb.Append("</sheets>");
            if (defNames.Count > 0) wb.Append("<definedNames>").Append(string.Join("", defNames.ToArray())).Append("</definedNames>");
            wb.Append("<calcPr calcId=\"191029\"/></workbook>");

            StringBuilder wr = new StringBuilder();
            wr.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            for (int i = 0; i < Sheets.Count; i++)
                wr.Append("<Relationship Id=\"rId").Append(i + 1).Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet").Append(i + 1).Append(".xml\"/>");
            wr.Append("<Relationship Id=\"rId").Append(Sheets.Count + 1).Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>");
            wr.Append("<Relationship Id=\"rId").Append(Sheets.Count + 2).Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>");
            wr.Append("</Relationships>");

            string now = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);
            string core = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" +
                "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" " +
                "xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">" +
                "<dc:title>" + XEsc(Title) + "</dc:title><dc:creator>" + XEsc(Creator) + "</dc:creator>" +
                "<dcterms:created xsi:type=\"dcterms:W3CDTF\">" + now + "</dcterms:created><dcterms:modified xsi:type=\"dcterms:W3CDTF\">" + now + "</dcterms:modified></cp:coreProperties>";
            string app = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" +
                "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">" +
                "<Application>Microsoft Excel</Application></Properties>";
            string rels = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/>" +
                "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties\" Target=\"docProps/app.xml\"/></Relationships>";

            List<KeyValuePair<string, string>> all = new List<KeyValuePair<string, string>>();
            all.Add(new KeyValuePair<string, string>("[Content_Types].xml", ct.ToString()));
            all.Add(new KeyValuePair<string, string>("_rels/.rels", rels));
            all.Add(new KeyValuePair<string, string>("docProps/app.xml", app));
            all.Add(new KeyValuePair<string, string>("docProps/core.xml", core));
            all.Add(new KeyValuePair<string, string>("xl/workbook.xml", wb.ToString()));
            all.Add(new KeyValuePair<string, string>("xl/_rels/workbook.xml.rels", wr.ToString()));
            all.AddRange(parts);
            all.Add(new KeyValuePair<string, string>("xl/styles.xml", styles.BuildXml()));
            all.Add(new KeyValuePair<string, string>("xl/sharedStrings.xml", sbSst.ToString()));

            UTF8Encoding enc = new UTF8Encoding(false);
            using (MemoryStream ms = new MemoryStream())
            {
                using (ZipArchive zip = new ZipArchive(ms, ZipArchiveMode.Create, true))
                {
                    for (int i = 0; i < all.Count; i++)
                    {
                        ZipArchiveEntry entry = zip.CreateEntry(all[i].Key, CompressionLevel.Optimal);
                        using (Stream st = entry.Open())
                        {
                            byte[] bytes = enc.GetBytes(all[i].Value);
                            st.Write(bytes, 0, bytes.Length);
                        }
                    }
                }
                return ms.ToArray();
            }
        }

        public void Save(string path)
        {
            string full = Path.GetFullPath(path);
            string dir = Path.GetDirectoryName(full);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
            byte[] data = BuildBytes();
            string tmp = Path.Combine(string.IsNullOrEmpty(dir) ? "." : dir, "." + Path.GetFileName(full) + "." + Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                using (FileStream fs = new FileStream(tmp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    fs.Write(data, 0, data.Length);
                    fs.Flush(true);
                }
                if (File.Exists(full))
                {
                    try
                    {
                        SafeFile.Replace(tmp, full);
                    }
                    catch (PlatformNotSupportedException)
                    {
                        string bak = full + ".bak_" + Guid.NewGuid().ToString("N");
                        File.Move(full, bak);
                        try
                        {
                            File.Move(tmp, full);
                            try { File.Delete(bak); } catch { }
                        }
                        catch
                        {
                            try { if (!File.Exists(full) && File.Exists(bak)) File.Move(bak, full); } catch { }
                            throw;
                        }
                    }
                }
                else
                {
                    File.Move(tmp, full);
                }
            }
            catch (Exception ex)
            {
                try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
                throw new IOException("Excel ファイルに書き込めません（Excel などで開いている場合は閉じてください）: " + full + " / " + ex.Message, ex);
            }
        }
    }

    // ==================================================================
    //  CSV データ分布レポート（Excel ブック構築）
    // ==================================================================
    public static class DistReportBuilder
    {
        static int SheetHeader(XlsxSheet sh, string title, string sub, string desc, int lastCol)
        {
            sh.SetW(1, 1.8);
            sh.SetC(1, 2, title, "title");
            sh.SetH(1, 30.0);
            sh.SetM(2, 2, 2, lastCol, sub, "n.s9.wrap");
            if (!string.IsNullOrEmpty(desc)) sh.SetM(3, 2, 3, lastCol, desc, "note");
            return 5;
        }

        static int H2(XlsxSheet sh, int r, string text, int lastCol)
        {
            for (int c = 2; c <= lastCol; c++) sh.SetC(r, c, null, "h2");
            sh.SetC(r, 2, text, "h2");
            sh.SetH(r, 22.0);
            return r + 1;
        }

        static int H3(XlsxSheet sh, int r, string text, int lastCol)
        {
            sh.SetM(r, 2, r, lastCol, text, "h3");
            sh.SetH(r, 19.0);
            return r + 1;
        }

        static void KV(XlsxSheet sh, int r, int c1, int c2, int c3, int c4, string key, object val, string valStyle)
        {
            sh.SetM(r, c1, r, c2, key, "kvk");
            sh.SetM(r, c3, r, c4, val, valStyle ?? "kvv");
        }

        static string JudgeStyle(string j, string zebra)
        {
            if (j == "OK") return "td.c.nvb" + zebra;
            if (j == "要確認" || j == "警告") return "td.c.wb" + zebra;
            if (j == "注意") return "td.c.w" + zebra;
            return "td.c" + zebra;
        }

        static string DistLabelStyle(string lbl, string zebra)
        {
            if (lbl == "全て空白" || lbl == "データなし") return "td.c.wb" + zebra;
            if (lbl == "偏り大" || lbl == "単一値(固定)") return "td.c.w" + zebra;
            if (lbl == "全件一意" || lbl == "均等分布") return "td.c.nv" + zebra;
            return "td.c" + zebra;
        }

        static void AutoFitColumn(XlsxSheet sh, int col, int rowStart, int rowEnd, double minW, double maxW)
        {
            double best = minW;
            for (int r = rowStart; r <= rowEnd; r++)
            {
                long k = XlsxSheet.Key(r, col);
                XlsxCell cell;
                if (!sh.Cells.TryGetValue(k, out cell) || cell.Value == null) continue;
                if (sh.MergeW.ContainsKey(k) || sh.MergeSkip.Contains(k)) continue;
                string txt;
                if (cell.Value is string) txt = (string)cell.Value;
                else if (cell.Value is DateTime) txt = "2026/01/01 00:00:00";
                else txt = Convert.ToDouble(cell.Value, CultureInfo.InvariantCulture).ToString("#,##0.00", CultureInfo.InvariantCulture);
                double w = XlsxBook.GetTextWidth(txt, 10.0) + 3.2;
                if (w > best) best = w;
            }
            if (best > maxW) best = maxW;
            sh.SetW(col, Math.Round(best, 1));
        }

        static string FormatNumOrDash(double v, string fmt)
        {
            return (double.IsNaN(v) || double.IsInfinity(v)) ? "－" : v.ToString(fmt, CultureInfo.InvariantCulture);
        }

        public static void BuildAndSave(FolderDist fd, string outPath, Action<int, string> progress, Func<bool> cancelled)
        {
            XlsxBook book = new XlsxBook();
            book.Title = "CSV データ分布分析レポート";
            book.Creator = "JMeter CSV エディタ " + (fd.Options != null ? fd.Options.ToolVersion : "");

            // 1. シートを予約（目次リンクを先に確定させる）
            XlsxSheet shSum = book.AddSheet("サマリー");
            shSum.TabColor = XlsxPalette.Accent;
            XlsxSheet shCols = book.AddSheet("列別分布一覧");
            shCols.TabColor = XlsxPalette.TabSub;
            XlsxSheet shFreq = book.AddSheet("頻度分布_上位値");
            shFreq.TabColor = XlsxPalette.TabSub2;
            XlsxSheet shNum = null;
            if (fd.NumericColCount > 0)
            {
                shNum = book.AddSheet("数値分布・ヒストグラム");
                shNum.TabColor = XlsxPalette.TabSub2;
            }

            int maxDetail = fd.Options != null ? Math.Max(0, fd.Options.MaxDetailSheets) : 30;
            List<KeyValuePair<FileDist, XlsxSheet>> detailSheets = new List<KeyValuePair<FileDist, XlsxSheet>>();
            for (int i = 0; i < fd.Files.Count && detailSheets.Count < maxDetail; i++)
            {
                FileDist f = fd.Files[i];
                string baseName = Path.GetFileNameWithoutExtension(f.FileName);
                string prefix = (i + 1).ToString("D2") + "_";
                XlsxSheet dsh = book.AddSheet(prefix + baseName);
                f.SheetName = dsh.Name;
                detailSheets.Add(new KeyValuePair<FileDist, XlsxSheet>(f, dsh));
            }

            if (cancelled != null && cancelled()) return;
            if (progress != null) progress(78, "Excel シートを構築中: 列別分布一覧");

            // 2. 列別分布一覧（ファイル→先頭行マップも記録してサマリーからリンクできるようにする）
            Dictionary<string, int> fileFirstColRow = BuildColumnsSheet(shCols, fd);
            if (cancelled != null && cancelled()) return;

            if (progress != null) progress(82, "Excel シートを構築中: 頻度分布_上位値");
            BuildFreqSheet(shFreq, fd);
            if (cancelled != null && cancelled()) return;

            if (shNum != null)
            {
                if (progress != null) progress(85, "Excel シートを構築中: 数値分布・ヒストグラム");
                BuildNumericSheet(shNum, fd);
            }

            // 3. サマリーシート
            if (progress != null) progress(88, "Excel シートを構築中: サマリー");
            BuildSummarySheet(shSum, fd, shCols.Name, shFreq.Name, shNum != null ? shNum.Name : null, fileFirstColRow, detailSheets);
            if (cancelled != null && cancelled()) return;

            // 4. 個別 CSV 詳細シート
            for (int i = 0; i < detailSheets.Count; i++)
            {
                if (cancelled != null && cancelled()) return;
                if (progress != null)
                    progress(90 + (int)((long)i * 7L / Math.Max(1, detailSheets.Count)), "Excel 詳細シート構築中 (" + (i + 1) + "/" + detailSheets.Count + "): " + detailSheets[i].Key.FileName);
                BuildFileDetailSheet(detailSheets[i].Value, detailSheets[i].Key, shSum.Name, fd.Options != null ? fd.Options.TopN : 10);
            }

            if (cancelled != null && cancelled()) return;
            if (progress != null) progress(98, "Excel ファイルを保存中…");
            book.Save(outPath);
        }

        static void BuildSummarySheet(XlsxSheet sh, FolderDist fd, string colsSheetName, string freqSheetName, string numSheetName,
            Dictionary<string, int> fileFirstColRow, List<KeyValuePair<FileDist, XlsxSheet>> detailSheets)
        {
            const int lastCol = 17; // B..Q (16 cols)
            sh.SetWs(2, 5.5, 30, 9.5, 11.5, 6.5, 8, 11, 7.5, 10, 10, 9.5, 8.5, 9, 9, 8, 34);
            string sub = "対象フォルダ: " + fd.TargetDir + "  ／  分析日時: " + fd.GeneratedAt.ToString("yyyy/MM/dd HH:mm:ss", CultureInfo.InvariantCulture) +
                "  ／  対象 CSV: " + fd.TotalFiles.ToString("N0") + " ファイル（総データ行数 " + fd.TotalDataRows.ToString("N0") + " 行）";
            string desc = "ファイルごとに空白や重複、値の偏り、文字数、数値の分布を調べ、JMeter で正しく読み込めるかを確認した結果です。" +
                "赤紫色の項目は確認が必要です。ファイル名のリンクから詳細を確認できます。";
            int r = SheetHeader(sh, "CSV データ分布分析レポート", sub, desc, lastCol);

            // 総合判定バナー
            r = H2(sh, r, "総合サマリー", lastCol);
            bool hasWarn = (fd.WarnAlertCount > 0 || fd.ErrorFiles > 0 || fd.TotalJmErrors > 0);
            bool hasCaution = (fd.CautionAlertCount > 0 || fd.TotalJmWarnings > 0);
            string verdict = hasWarn ? "要確認" : (hasCaution ? "注意あり" : "良好");
            sh.SetM(r, 2, r + 2, 4, verdict, hasWarn ? "vng" : (hasCaution ? "vng" : "vok"));
            List<string> lines = new List<string>();
            if (!hasWarn && !hasCaution)
                lines.Add("分析したファイルに警告や注意事項はありません。");
            else if (hasWarn)
                lines.Add("警告が " + fd.WarnAlertCount.ToString("N0") + " 件、注意事項が " + fd.CautionAlertCount.ToString("N0") + " 件あります。下の「検出された警告・注意一覧」で対象と対応方法を確認してください。");
            else
                lines.Add("注意事項が " + fd.CautionAlertCount.ToString("N0") + " 件あります。値の偏りや重複が試験の目的に合っているか確認してください。");
            lines.Add("対象 " + fd.TotalFiles.ToString("N0") + " ファイル（読み込み成功 " + fd.ReadableFiles.ToString("N0") + " 件、失敗 " + fd.ErrorFiles.ToString("N0") +
                " 件）。データは合計 " + fd.TotalDataRows.ToString("N0") + " 行、" + fd.TotalCols.ToString("N0") + " 列で、空白の割合は " +
                (fd.OverallEmptyRate * 100.0).ToString("0.00", CultureInfo.InvariantCulture) + "% です。");
            lines.Add("JMeter の読み込みチェックでエラー " + fd.TotalJmErrors.ToString("N0") + " 件、警告 " + fd.TotalJmWarnings.ToString("N0") +
                " 件。重複行を含むファイルは " + fd.DupRowFileCount.ToString("N0") + " 件、警告・注意のある列は " + fd.AlertColCount.ToString("N0") + " 列です。");
            sh.SetM(r, 5, r + 2, lastCol, string.Join("\n", lines.ToArray()), hasWarn ? "vtx.w" : "vtx");
            sh.SetH(r, 20.0); sh.SetH(r + 1, 20.0); sh.SetH(r + 2, 20.0);
            r += 4;

            // 分析概要 KV
            r = H2(sh, r, "分析条件・概要", lastCol);
            KV(sh, r, 2, 3, 4, 9, "対象フォルダ", fd.TargetDir, "kvv");
            KV(sh, r, 10, 11, 12, lastCol, "分析日時", fd.GeneratedAt, "kvv.dt.c");
            sh.SetMinW(12, lastCol, 22.0);
            r++;
            string scopeText = (fd.Options != null && fd.Options.Recursive ? "サブフォルダを含む" : "直下のみ") +
                (fd.Options != null && fd.Options.IncludeTsv ? "（*.csv / *.tsv）" : "（*.csv）");
            KV(sh, r, 2, 3, 4, 9, "検索範囲・対象拡張子", scopeText, "kvv");
            KV(sh, r, 10, 11, 12, lastCol, "総ファイルサイズ", Math.Round(fd.TotalBytes / 1024.0, 1).ToString("#,##0.0", CultureInfo.InvariantCulture) + " KB（" + fd.TotalBytes.ToString("#,##0", CultureInfo.InvariantCulture) + " バイト）", "kvv");
            r++;
            int topN = fd.Options != null ? fd.Options.TopN : 10;
            int maxSh = fd.Options != null ? fd.Options.MaxDetailSheets : 30;
            KV(sh, r, 2, 3, 4, 9, "頻度上位表示数 (Top N)", topN.ToString() + " 件（その他は集約表示）", "kvv");
            KV(sh, r, 10, 11, 12, lastCol, "個別ファイル詳細シート", detailSheets.Count.ToString() + " / " + fd.TotalFiles.ToString() + " ファイル（上限設定: " + maxSh.ToString() + "）", "kvv");
            r += 2;

            // 主要指標 KPI タイル（4 × 2）
            r = H2(sh, r, "主要指標", lastCol);
            object[][] kpis = new object[][]
            {
                new object[] { "対象 CSV ファイル数", fd.TotalFiles, "int", "読込成功 " + fd.ReadableFiles + " / 失敗 " + fd.ErrorFiles, fd.ErrorFiles > 0 },
                new object[] { "総データ行数", fd.TotalDataRows, "int", "合計レコード数（見出し除く）", fd.TotalDataRows == 0 },
                new object[] { "分析対象列数", fd.TotalCols, "int", "うち数値列 " + fd.NumericColCount + " 列", false },
                new object[] { "全体空白率", fd.OverallEmptyRate, "pct", "空白 " + fd.TotalEmptyCells.ToString("N0") + " / 全 " + fd.TotalCells.ToString("N0") + " セル", fd.OverallEmptyRate >= 0.05 },
                new object[] { "注意・偏り検出列", fd.AlertColCount, "int", "列の欠落、空白の多さ、値の偏りなど", fd.AlertColCount > 0 },
                new object[] { "重複行ありファイル", fd.DupRowFileCount, "int", "完全一致の重複行を含む CSV 数", fd.DupRowFileCount > 0 },
                new object[] { "JMeter チェック問題", fd.TotalJmErrors + fd.TotalJmWarnings, "int", "エラー " + fd.TotalJmErrors + " / 警告 " + fd.TotalJmWarnings, (fd.TotalJmErrors + fd.TotalJmWarnings) > 0 },
                new object[] { "平均ユニーク率", double.IsNaN(fd.AvgUniqueRate) ? (object)"－" : (object)fd.AvgUniqueRate, double.IsNaN(fd.AvgUniqueRate) ? "" : "pct1", "有効列の平均一意性（100%=全件一意）", false }
            };
            for (int ti = 0; ti < kpis.Length; ti++)
            {
                int row = r + (ti / 4) * 4;
                int c1 = 2 + (ti % 4) * 4;
                int c2 = c1 + 3;
                bool warn = (bool)kpis[ti][4];
                string fmt = (string)kpis[ti][2];
                string vst = warn ? "kpiv.wb" : "kpiv";
                if (!string.IsNullOrEmpty(fmt)) vst += "." + fmt;
                sh.SetM(row, c1, row, c2, kpis[ti][0], warn ? "kpilw" : "kpil");
                sh.SetM(row + 1, c1, row + 1, c2, kpis[ti][1], vst);
                sh.SetM(row + 2, c1, row + 2, c2, kpis[ti][3], "kpiu");
                sh.SetH(row, 18.0);
                sh.SetH(row + 1, 28.0);
                sh.SetH(row + 2, 18.0);
            }
            r += 8;

            // ファイル別分析一覧テーブル
            r = H2(sh, r, "CSV ファイル別 データ分布サマリー（" + fd.TotalFiles.ToString("N0") + " ファイル）", lastCol);
            string[] fHdr = new string[]
            {
                "No", "CSV ファイル（相対パス）", "サイズ(KB)", "文字コード", "改行", "区切り",
                "データ行数", "列数", "全体空白率", "重複行数", "重複行率",
                "注意列数", "JMeterエラー", "JMeter警告", "判定", "主な所見"
            };
            int fileHdrRow = r;
            for (int c = 0; c < fHdr.Length; c++) sh.SetC(r, 2 + c, fHdr[c], "th");
            sh.SetH(r, 26.0);
            r++;
            int fileFirstRow = r;

            long sumDupRows = 0;
            for (int i = 0; i < fd.Files.Count; i++)
            {
                FileDist f = fd.Files[i];
                string z = (i % 2 == 1) ? ".z" : "";
                sumDupRows += f.DupRowCount;
                sh.SetC(r, 2, i + 1, "td.int.c" + z);
                sh.SetC(r, 3, f.RelPath, "td.l.wrap.link" + z);
                if (!string.IsNullOrEmpty(f.SheetName))
                {
                    sh.Links.Add(new XlsxLink(XlsxBook.CRef(r, 3), f.SheetName, "A1", f.RelPath));
                }
                else
                {
                    int targetRow;
                    if (fileFirstColRow.TryGetValue(f.RelPath, out targetRow))
                        sh.Links.Add(new XlsxLink(XlsxBook.CRef(r, 3), colsSheetName, "B" + targetRow, f.RelPath));
                }
                sh.SetC(r, 4, Math.Round(f.FileSize / 1024.0, 1), "td.d1.r" + z);
                sh.SetC(r, 5, string.IsNullOrEmpty(f.LoadError) ? f.EncLabel : "読込失敗", string.IsNullOrEmpty(f.LoadError) ? ("td.c" + z) : ("td.c.wb" + z));
                sh.SetC(r, 6, string.IsNullOrEmpty(f.LoadError) ? f.Newline : "－", "td.c" + z);
                sh.SetC(r, 7, string.IsNullOrEmpty(f.LoadError) ? f.DelimName : "－", "td.c" + z);
                sh.SetC(r, 8, f.DataRows, (f.DataRows == 0 ? "td.int.r.wb" : "td.int.r") + z);
                sh.SetC(r, 9, f.ColCount, "td.int.r" + z);
                sh.SetC(r, 10, f.EmptyRate, (f.EmptyRate >= 0.20 ? "td.pct1.r.wb" : (f.EmptyRate > 0 ? "td.pct1.r.w" : "td.pct1.r")) + z);
                sh.SetC(r, 11, f.DupRowCount, (f.DupRowCount > 0 ? "td.int.r.w" : "td.int.r") + z);
                sh.SetC(r, 12, f.DupRowRate, (f.DupRowRate >= 0.10 ? "td.pct1.r.w" : "td.pct1.r") + z);
                int alc = f.WarnColCount + f.CautionColCount;
                sh.SetC(r, 13, alc, (f.WarnColCount > 0 ? "td.int.r.wb" : (alc > 0 ? "td.int.r.w" : "td.int.r")) + z);
                sh.SetC(r, 14, f.JmErrors, (f.JmErrors > 0 ? "td.int.r.wb" : "td.int.r") + z);
                sh.SetC(r, 15, f.JmWarnings, (f.JmWarnings > 0 ? "td.int.r.w" : "td.int.r") + z);
                sh.SetC(r, 16, f.Judgment, JudgeStyle(f.Judgment, z));
                sh.SetC(r, 17, f.SummaryNotes, (f.Judgment == "要確認" ? "td.l.wrap.w" : "td.l.wrap") + z);
                r++;
            }
            int fileLastRow = r - 1;
            if (fd.Files.Count > 0)
            {
                sh.SetC(r, 2, "", "tot.c");
                sh.SetC(r, 3, "合計 / 全体（" + fd.Files.Count.ToString("N0") + " ファイル）", "tot.l");
                sh.SetC(r, 4, Math.Round(fd.TotalBytes / 1024.0, 1), "tot.d1.r");
                sh.SetC(r, 5, "", "tot.c");
                sh.SetC(r, 6, "", "tot.c");
                sh.SetC(r, 7, "", "tot.c");
                sh.SetC(r, 8, fd.TotalDataRows, "tot.int.r");
                sh.SetC(r, 9, fd.TotalCols, "tot.int.r");
                sh.SetC(r, 10, fd.OverallEmptyRate, fd.OverallEmptyRate >= 0.05 ? "tot.pct1.r.wb" : "tot.pct1.r");
                sh.SetC(r, 11, sumDupRows, sumDupRows > 0 ? "tot.int.r.w" : "tot.int.r");
                sh.SetC(r, 12, fd.TotalDataRows > 0 ? (double)sumDupRows / fd.TotalDataRows : 0.0, "tot.pct1.r");
                sh.SetC(r, 13, fd.AlertColCount, fd.AlertColCount > 0 ? "tot.int.r.w" : "tot.int.r");
                sh.SetC(r, 14, fd.TotalJmErrors, fd.TotalJmErrors > 0 ? "tot.int.r.wb" : "tot.int.r");
                sh.SetC(r, 15, fd.TotalJmWarnings, fd.TotalJmWarnings > 0 ? "tot.int.r.w" : "tot.int.r");
                sh.SetC(r, 16, verdict, hasWarn ? "tot.c.wb" : (hasCaution ? "tot.c.w" : "tot.c.nvb"));
                sh.SetC(r, 17, "警告 " + fd.WarnAlertCount + " 件／注意 " + fd.CautionAlertCount + " 件", hasWarn ? "tot.l.w" : "tot.l");
                r++;

                // DataBar（空白率・重複行率）
                AutoFitColumn(sh, 3, fileHdrRow, fileLastRow, 24.0, 44.0);
                sh.DataBars.Add(new XlsxDataBar(XlsxBook.CRef(fileFirstRow, 10) + ":" + XlsxBook.CRef(fileLastRow, 10), XlsxPalette.BarWarn, 1.0));
                sh.DataBars.Add(new XlsxDataBar(XlsxBook.CRef(fileFirstRow, 12) + ":" + XlsxBook.CRef(fileLastRow, 12), XlsxPalette.BarNavy, 1.0));
            }
            if (fd.Files.Count > detailSheets.Count)
            {
                sh.SetM(r, 2, r, lastCol, "※ ファイル数が個別シート上限（" + detailSheets.Count + "）を超えているため、残りのファイルは「列別分布一覧」「頻度分布_上位値」で確認できます（-MaxSheets で上限を変更可能）。", "note");
                r++;
            }
            r++;

            // グラフセクション（対象ファイルがある場合、先頭最大 15 ファイルのデータ行数と空白率・重複行率を可視化）
            if (fd.Files.Count > 0)
            {
                int chartN = Math.Min(15, fd.Files.Count);
                int chartEndRow = fileFirstRow + chartN - 1;
                string[] cats = new string[chartN];
                double[] rowVals = new double[chartN];
                double[] emptyVals = new double[chartN];
                double[] dupVals = new double[chartN];
                for (int i = 0; i < chartN; i++)
                {
                    cats[i] = fd.Files[i].RelPath;
                    rowVals[i] = fd.Files[i].DataRows;
                    emptyVals[i] = fd.Files[i].EmptyRate;
                    dupVals[i] = fd.Files[i].DupRowRate;
                }
                r = H2(sh, r, "グラフ: ファイル別データ件数・品質指標" + (fd.Files.Count > chartN ? "（先頭 " + chartN + " ファイル）" : ""), lastCol);
                int chartTop = r;
                int chartHeight = Math.Max(13, Math.Min(18, chartN + 5));

                XlsxChart chRows = new XlsxChart();
                chRows.Type = "bar";
                chRows.Title = "ファイル別 データ行数";
                chRows.CatRef = XlsxBook.ARef(sh, fileFirstRow, 3, chartEndRow, 3);
                chRows.Cats = cats;
                chRows.YFmt = "#,##0";
                XlsxChartSeries sRows = new XlsxChartSeries();
                sRows.Name = "データ行数";
                sRows.NameRef = XlsxBook.ARef(sh, fileHdrRow, 8, fileHdrRow, 8);
                sRows.ValRef = XlsxBook.ARef(sh, fileFirstRow, 8, chartEndRow, 8);
                sRows.Values = rowVals;
                sRows.Color = XlsxPalette.Accent;
                chRows.Series.Add(sRows);
                sh.AddChart(2, chartTop, 10, chartTop + chartHeight, chRows);

                XlsxChart chQual = new XlsxChart();
                chQual.Type = "col";
                chQual.Title = "ファイル別 空白率・重複行率";
                chQual.CatRef = XlsxBook.ARef(sh, fileFirstRow, 3, chartEndRow, 3);
                chQual.Cats = cats;
                chQual.YFmt = "0.0%";
                chQual.ShowLegend = true;
                XlsxChartSeries sEmp = new XlsxChartSeries();
                sEmp.Name = "全体空白率";
                sEmp.NameRef = XlsxBook.ARef(sh, fileHdrRow, 10, fileHdrRow, 10);
                sEmp.ValRef = XlsxBook.ARef(sh, fileFirstRow, 10, chartEndRow, 10);
                sEmp.Values = emptyVals;
                sEmp.Color = XlsxPalette.Warn;
                XlsxChartSeries sDup = new XlsxChartSeries();
                sDup.Name = "重複行率";
                sDup.NameRef = XlsxBook.ARef(sh, fileHdrRow, 12, fileHdrRow, 12);
                sDup.ValRef = XlsxBook.ARef(sh, fileFirstRow, 12, chartEndRow, 12);
                sDup.Values = dupVals;
                sDup.Color = XlsxPalette.ChartGray1;
                chQual.Series.Add(sEmp);
                chQual.Series.Add(sDup);
                sh.AddChart(10, chartTop, lastCol + 1, chartTop + chartHeight, chQual);

                r = chartTop + chartHeight + 1;
            }

            // 検出された警告・注意一覧
            r = H2(sh, r, "検出された警告・注意一覧（" + fd.AllAlerts.Count.ToString("N0") + " 件）", lastCol);
            sh.SetM(r, 2, r, 2, "重要度", "th");
            sh.SetM(r, 3, r, 4, "CSV ファイル", "th");
            sh.SetM(r, 5, r, 6, "対象列", "th");
            sh.SetM(r, 7, r, 8, "分類", "th");
            sh.SetM(r, 9, r, 13, "内容（根拠の数値）", "th");
            sh.SetM(r, 14, r, lastCol, "確認・対応のポイント", "th");
            sh.SetH(r, 24.0);
            r++;
            if (fd.AllAlerts.Count == 0)
            {
                sh.SetM(r, 2, r, lastCol, "警告・注意に該当する項目は検出されませんでした。", "td.c.nv");
                r++;
            }
            else
            {
                int maxAlerts = Math.Min(100, fd.AllAlerts.Count);
                for (int i = 0; i < maxAlerts; i++)
                {
                    DistAlert al = fd.AllAlerts[i];
                    string z = (i % 2 == 1) ? ".z" : "";
                    sh.SetC(r, 2, al.SeverityText, JudgeStyle(al.SeverityText, z));
                    sh.SetM(r, 3, r, 4, al.FileRel, "td.l.wrap" + z);
                    sh.SetM(r, 5, r, 6, al.ColName, "td.l.wrap" + z);
                    sh.SetM(r, 7, r, 8, al.Category, "td.c" + z);
                    sh.SetM(r, 9, r, 13, al.Message, (al.Severity >= 2 ? "td.l.wrap.wb" : "td.l.wrap.w") + z);
                    sh.SetM(r, 14, r, lastCol, al.Action, "td.l.wrap" + z);
                    r++;
                }
                if (fd.AllAlerts.Count > maxAlerts)
                {
                    sh.SetM(r, 2, r, lastCol, "※ 警告・注意が 100 件を超えるため、上位 100 件を表示しています（全列の所見は「" + colsSheetName + "」シートで確認できます）。", "note");
                    r++;
                }
            }
            r++;

            // シート構成（目次）
            r = H2(sh, r, "シートの構成（クリックで移動）", lastCol);
            sh.SetM(r, 2, r, 5, "シート名", "th");
            sh.SetM(r, 6, r, lastCol, "内容", "th");
            sh.SetH(r, 22.0);
            r++;
            List<string[]> toc = new List<string[]>();
            toc.Add(new string[] { colsSheetName, "各ファイルの列ごとに、データ型、空白率、値の重複や偏り、文字数、数値の分布を比較できます。" });
            toc.Add(new string[] { freqSheetName, "各列で出現回数が多い上位 " + topN + " 件の値とその割合、累積割合を確認できます。" });
            if (numSheetName != null)
                toc.Add(new string[] { numSheetName, "数値列の詳細統計（最小・四分位・中央値・平均・90/95%tile・最大・標準偏差・IQR）および階級別ヒストグラム" });
            for (int i = 0; i < detailSheets.Count; i++)
            {
                FileDist df = detailSheets[i].Key;
                toc.Add(new string[] { detailSheets[i].Value.Name, df.RelPath + " の個別詳細分析（基本情報・列分布・代表列グラフ・列別 Top-" + topN + " 頻度表" + (df.DataRows > 0 ? "・" + df.DataRows.ToString("N0") + " 行 × " + df.ColCount + " 列" : "") + "）" });
            }
            for (int i = 0; i < toc.Count; i++)
            {
                string z = (i % 2 == 1) ? ".z" : "";
                sh.SetM(r, 2, r, 5, toc[i][0], "td.l.link" + z);
                sh.Links.Add(new XlsxLink(XlsxBook.CRef(r, 2), toc[i][0], "A1", toc[i][0]));
                sh.SetM(r, 6, r, lastCol, toc[i][1], "td.l.wrap" + z);
                r++;
            }

            sh.FreezeRows = 4;
            sh.PrintRows = "$1:$4";
        }

        static Dictionary<string, int> BuildColumnsSheet(XlsxSheet sh, FolderDist fd)
        {
            const int lastCol = 29; // B..AC (28 cols)
            sh.SetWs(2, 5.5, 28, 6.5, 20, 14, 10, 10, 9, 9.5, 8.5, 10, 9.5, 9.5, 24, 9.5, 9.5, 9.5, 9, 11.5, 8, 8.5, 8, 11, 11, 11, 11, 11, 30);
            string sub = "対象フォルダ: " + fd.TargetDir + "  ／  総列数: " + fd.TotalCols.ToString("N0") + " 列（全 " + fd.TotalFiles.ToString("N0") + " CSV ファイル）";
            string desc = "ファイルをまたいで列ごとの分布を比較できます。均等度は 1 に近いほど各値の出現回数が均等で、0 に近いほど特定の値に偏っています。フィルターでファイル名や分布特性、空白率を絞り込めます。";
            int r = SheetHeader(sh, "列別データ分布一覧（全 CSV 横断）", sub, desc, lastCol);

            string[] hdr = new string[]
            {
                "No", "CSV ファイル", "列番号", "列名（変数名）", "推定型",
                "データ行数", "有効件数", "空白件数", "空白率", "列欠損数",
                "ユニーク数", "ユニーク率", "重複件数", "最頻値（Mode）", "最頻値件数",
                "Top1占有率", "Top3占有率", "均等度", "分布特性",
                "最小長", "平均長", "最大長",
                "数値最小", "数値中央値", "数値平均", "数値90%tile", "数値最大",
                "注意・所見"
            };
            int hdrRow = r;
            for (int c = 0; c < hdr.Length; c++) sh.SetC(r, 2 + c, hdr[c], "th");
            sh.SetH(r, 28.0);
            r++;
            int firstRow = r;

            Dictionary<string, int> firstRowByFile = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            int no = 1;
            for (int fi = 0; fi < fd.Files.Count; fi++)
            {
                FileDist f = fd.Files[fi];
                if (!string.IsNullOrEmpty(f.LoadError)) continue;
                for (int ci = 0; ci < f.Columns.Count; ci++)
                {
                    if (!firstRowByFile.ContainsKey(f.RelPath)) firstRowByFile[f.RelPath] = r;
                    ColDist c = f.Columns[ci];
                    string z = ((no - 1) % 2 == 1) ? ".z" : "";
                    sh.SetC(r, 2, no, "td.int.c" + z);
                    sh.SetC(r, 3, f.RelPath, "td.l.wrap" + z);
                    sh.SetC(r, 4, c.ColIndex + 1, "td.int.c" + z);
                    sh.SetC(r, 5, c.ColName, "td.l.b.wrap" + z);
                    sh.SetC(r, 6, c.InferredType, (c.InferredType == "空のみ" ? "td.c.wb" : (c.InferredType == "混在(数値/文字)" ? "td.c.w" : "td.c")) + z);
                    sh.SetC(r, 7, c.TotalRows, "td.int.r" + z);
                    sh.SetC(r, 8, c.NonEmptyCount, "td.int.r" + z);
                    sh.SetC(r, 9, c.EmptyCount, (c.EmptyCount > 0 && c.EmptyRate >= 0.20 ? "td.int.r.w" : "td.int.r") + z);
                    sh.SetC(r, 10, c.EmptyRate, (c.EmptyRate >= 1.0 ? "td.pct1.r.wb" : (c.EmptyRate >= 0.20 ? "td.pct1.r.w" : "td.pct1.r")) + z);
                    sh.SetC(r, 11, c.MissingCount, (c.MissingCount > 0 ? "td.int.r.wb" : "td.int.r") + z);
                    sh.SetC(r, 12, c.DistinctCount, "td.int.r" + z);
                    sh.SetC(r, 13, c.NonEmptyCount > 0 ? (object)c.UniqueRate : "－", c.NonEmptyCount > 0 ? ("td.pct1.r" + z) : ("td.c" + z));
                    sh.SetC(r, 14, c.DuplicateCount, "td.int.r" + z);
                    sh.SetC(r, 15, c.NonEmptyCount > 0 ? c.ModeValue : "－", "td.txt.l.wrap" + z);
                    sh.SetC(r, 16, c.ModeCount, "td.int.r" + z);
                    sh.SetC(r, 17, c.NonEmptyCount > 0 ? (object)c.Top1Rate : "－", c.NonEmptyCount > 0 ? (((c.DistinctCount >= 2 && c.Top1Rate >= 0.80) ? "td.pct1.r.w" : "td.pct1.r") + z) : ("td.c" + z));
                    sh.SetC(r, 18, c.NonEmptyCount > 0 ? (object)c.Top3Rate : "－", c.NonEmptyCount > 0 ? ("td.pct1.r" + z) : ("td.c" + z));
                    sh.SetC(r, 19, !double.IsNaN(c.NormEntropy) ? (object)c.NormEntropy : "－", !double.IsNaN(c.NormEntropy) ? ((c.NormEntropy < 0.50 ? "td.d3.r.w" : "td.d3.r") + z) : ("td.c" + z));
                    sh.SetC(r, 20, c.DistLabel, DistLabelStyle(c.DistLabel, z));
                    sh.SetC(r, 21, c.NonEmptyCount > 0 ? (object)c.MinLen : "－", c.NonEmptyCount > 0 ? ("td.int.r" + z) : ("td.c" + z));
                    sh.SetC(r, 22, c.NonEmptyCount > 0 ? (object)c.AvgLen : "－", c.NonEmptyCount > 0 ? ("td.d1.r" + z) : ("td.c" + z));
                    sh.SetC(r, 23, c.NonEmptyCount > 0 ? (object)c.MaxLen : "－", c.NonEmptyCount > 0 ? ("td.int.r" + z) : ("td.c" + z));
                    if (c.IsNumeric && c.NumericCount > 0)
                    {
                        sh.SetC(r, 24, c.NumMin, "td.d2.r" + z);
                        sh.SetC(r, 25, c.NumMedian, "td.d2.r" + z);
                        sh.SetC(r, 26, c.NumMean, "td.d2.r" + z);
                        sh.SetC(r, 27, c.NumP90, "td.d2.r" + z);
                        sh.SetC(r, 28, c.NumMax, "td.d2.r" + z);
                    }
                    else
                    {
                        for (int nc = 24; nc <= 28; nc++) sh.SetC(r, nc, "－", "td.c" + z);
                    }
                    sh.SetC(r, 29, c.NotesText, (c.HasWarning ? "td.l.wrap.wb" : (c.HasCaution ? "td.l.wrap.w" : "td.l.wrap")) + z);
                    r++;
                    no++;
                }
            }
            int lastRow = r - 1;
            if (lastRow >= firstRow)
            {
                AutoFitColumn(sh, 3, hdrRow, lastRow, 22.0, 42.0);
                AutoFitColumn(sh, 5, hdrRow, lastRow, 14.0, 32.0);
                sh.Filter = XlsxBook.CRef(hdrRow, 2) + ":" + XlsxBook.CRef(lastRow, lastCol);
                sh.DataBars.Add(new XlsxDataBar(XlsxBook.CRef(firstRow, 10) + ":" + XlsxBook.CRef(lastRow, 10), XlsxPalette.BarWarn, 1.0));
                sh.DataBars.Add(new XlsxDataBar(XlsxBook.CRef(firstRow, 13) + ":" + XlsxBook.CRef(lastRow, 13), XlsxPalette.BarNavy, 1.0));
                sh.DataBars.Add(new XlsxDataBar(XlsxBook.CRef(firstRow, 17) + ":" + XlsxBook.CRef(lastRow, 17), XlsxPalette.BarNavy, 1.0));
            }
            else
            {
                sh.SetM(r, 2, r, lastCol, "分析対象の列がありません。", "td.c");
            }
            sh.FreezeRows = hdrRow;
            sh.FreezeCols = 5;
            sh.PrintRows = "$" + hdrRow + ":$" + hdrRow;
            return firstRowByFile;
        }

        static void BuildFreqSheet(XlsxSheet sh, FolderDist fd)
        {
            const int lastCol = 10; // B..J (9 cols)
            int topN = fd.Options != null ? fd.Options.TopN : 10;
            sh.SetWs(2, 28, 7, 22, 13, 8, 42, 11, 11, 11);
            string sub = "対象フォルダ: " + fd.TargetDir + "  ／  各列の出現頻度 上位 " + topN + " 値（残りは「その他」として集約）";
            string desc = "全 CSV の全列について、出現回数の多い値から順に構成比・累積構成比を一覧表示します。値は文字列書式（@）で出力しているため、0埋めコード等もそのまま確認できます。";
            int r = SheetHeader(sh, "頻度分布（上位 " + topN + " 値一覧）", sub, desc, lastCol);

            string[] hdr = new string[] { "CSV ファイル", "列番号", "列名（変数名）", "推定型", "順位", "値（出現頻度順）", "件数", "構成比", "累積構成比" };
            int hdrRow = r;
            for (int c = 0; c < hdr.Length; c++) sh.SetC(r, 2 + c, hdr[c], "th");
            sh.SetH(r, 24.0);
            r++;
            int firstRow = r;
            int rowIdx = 0;

            for (int fi = 0; fi < fd.Files.Count; fi++)
            {
                FileDist f = fd.Files[fi];
                if (!string.IsNullOrEmpty(f.LoadError)) continue;
                for (int ci = 0; ci < f.Columns.Count; ci++)
                {
                    ColDist c = f.Columns[ci];
                    if (c.TopValues.Count == 0) continue;
                    for (int vi = 0; vi < c.TopValues.Count; vi++)
                    {
                        ValFreq vf = c.TopValues[vi];
                        string z = (rowIdx % 2 == 1) ? ".z" : "";
                        sh.SetC(r, 2, f.RelPath, "td.l.wrap" + z);
                        sh.SetC(r, 3, c.ColIndex + 1, "td.int.c" + z);
                        sh.SetC(r, 4, c.ColName, "td.l.wrap" + z);
                        sh.SetC(r, 5, c.InferredType, "td.c" + z);
                        sh.SetC(r, 6, vi + 1, "td.int.c" + z);
                        sh.SetC(r, 7, vf.DisplayValue, "td.txt.l.wrap" + z);
                        sh.SetC(r, 8, vf.Count, "td.int.r" + z);
                        sh.SetC(r, 9, vf.Ratio, (vi == 0 && c.DistinctCount >= 2 && vf.Ratio >= 0.80 ? "td.pct1.r.w" : "td.pct1.r") + z);
                        sh.SetC(r, 10, vf.CumRatio, "td.pct1.r" + z);
                        r++;
                        rowIdx++;
                    }
                    if (c.OtherCount > 0)
                    {
                        sh.SetC(r, 2, f.RelPath, "sub.l.wrap");
                        sh.SetC(r, 3, c.ColIndex + 1, "sub.int.c");
                        sh.SetC(r, 4, c.ColName, "sub.l.wrap");
                        sh.SetC(r, 5, c.InferredType, "sub.c");
                        sh.SetC(r, 6, "その他", "sub.c");
                        sh.SetC(r, 7, "（その他 " + c.OtherDistinctCount.ToString("N0") + " 種類の合計）", "sub.l");
                        sh.SetC(r, 8, c.OtherCount, "sub.int.r");
                        sh.SetC(r, 9, c.OtherRatio, "sub.pct1.r");
                        sh.SetC(r, 10, 1.0, "sub.pct1.r");
                        r++;
                        rowIdx++;
                    }
                }
            }
            int lastRow = r - 1;
            if (lastRow >= firstRow)
            {
                AutoFitColumn(sh, 2, hdrRow, lastRow, 22.0, 42.0);
                AutoFitColumn(sh, 4, hdrRow, lastRow, 16.0, 32.0);
                sh.Filter = XlsxBook.CRef(hdrRow, 2) + ":" + XlsxBook.CRef(lastRow, lastCol);
                sh.DataBars.Add(new XlsxDataBar(XlsxBook.CRef(firstRow, 9) + ":" + XlsxBook.CRef(lastRow, 9), XlsxPalette.BarNavy, 1.0));
            }
            else
            {
                sh.SetM(r, 2, r, lastCol, "有効なデータ値がありません。", "td.c");
            }
            sh.FreezeRows = hdrRow;
            sh.PrintRows = "$" + hdrRow + ":$" + hdrRow;
        }

        static void BuildNumericSheet(XlsxSheet sh, FolderDist fd)
        {
            const int lastCol = 16; // B..P (15 cols)
            sh.SetWs(2, 26, 20, 10, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 9, 9);
            string sub = "対象フォルダ: " + fd.TargetDir + "  ／  数値列数: " + fd.NumericColCount.ToString("N0") + " 列";
            string desc = "数値列の代表値とばらつき、区間ごとの件数と割合を示します。空白や数値として読み取れない値は集計に含めません。";
            int r = SheetHeader(sh, "数値列の統計・ヒストグラム分布", sub, desc, lastCol);

            // 表1: 数値統計一覧
            r = H2(sh, r, "数値列 要約統計量一覧", lastCol);
            string[] hdr1 = new string[]
            {
                "CSV ファイル", "列名（変数名）", "数値件数", "最小", "25%tile(Q1)", "中央値(50%)",
                "平均", "75%tile(Q3)", "90%tile", "95%tile", "最大", "標準偏差", "IQR", "0の件数", "負数件数"
            };
            int hdr1Row = r;
            for (int c = 0; c < hdr1.Length; c++) sh.SetC(r, 2 + c, hdr1[c], "th");
            sh.SetH(r, 24.0);
            r++;
            int idx = 0;
            for (int fi = 0; fi < fd.Files.Count; fi++)
            {
                FileDist f = fd.Files[fi];
                if (!string.IsNullOrEmpty(f.LoadError)) continue;
                for (int ci = 0; ci < f.Columns.Count; ci++)
                {
                    ColDist c = f.Columns[ci];
                    if (!c.IsNumeric || c.NumericCount == 0) continue;
                    string z = (idx % 2 == 1) ? ".z" : "";
                    sh.SetC(r, 2, f.RelPath, "td.l.wrap" + z);
                    sh.SetC(r, 3, c.ColName, "td.l.b.wrap" + z);
                    sh.SetC(r, 4, c.NumericCount, "td.int.r" + z);
                    sh.SetC(r, 5, c.NumMin, "td.d2.r" + z);
                    sh.SetC(r, 6, c.NumQ1, "td.d2.r" + z);
                    sh.SetC(r, 7, c.NumMedian, "td.d2.r.b" + z);
                    sh.SetC(r, 8, c.NumMean, "td.d2.r" + z);
                    sh.SetC(r, 9, c.NumQ3, "td.d2.r" + z);
                    sh.SetC(r, 10, c.NumP90, "td.d2.r" + z);
                    sh.SetC(r, 11, c.NumP95, "td.d2.r" + z);
                    sh.SetC(r, 12, c.NumMax, "td.d2.r" + z);
                    sh.SetC(r, 13, c.NumStdDev, "td.d2.r" + z);
                    sh.SetC(r, 14, c.NumIqr, "td.d2.r" + z);
                    sh.SetC(r, 15, c.ZeroCount, "td.int.r" + z);
                    sh.SetC(r, 16, c.NegativeCount, (c.NegativeCount > 0 ? "td.int.r.w" : "td.int.r") + z);
                    r++;
                    idx++;
                }
            }
            r++;

            // 表2: 階級別ヒストグラム
            r = H2(sh, r, "階級別度数分布（ヒストグラム）", lastCol);
            sh.SetM(r, 2, r, 3, "CSV ファイル", "th");
            sh.SetM(r, 4, r, 5, "列名（変数名）", "th");
            sh.SetM(r, 6, r, 9, "階級区間", "th");
            sh.SetM(r, 10, r, 11, "件数", "th");
            sh.SetM(r, 12, r, 13, "構成比", "th");
            sh.SetM(r, 14, r, lastCol, "累積構成比", "th");
            sh.SetH(r, 24.0);
            r++;
            int hFirst = r;
            int hIdx = 0;
            for (int fi = 0; fi < fd.Files.Count; fi++)
            {
                FileDist f = fd.Files[fi];
                if (!string.IsNullOrEmpty(f.LoadError)) continue;
                for (int ci = 0; ci < f.Columns.Count; ci++)
                {
                    ColDist c = f.Columns[ci];
                    if (!c.IsNumeric || c.Histogram.Count == 0) continue;
                    for (int bi = 0; bi < c.Histogram.Count; bi++)
                    {
                        HistBin hb = c.Histogram[bi];
                        string z = (hIdx % 2 == 1) ? ".z" : "";
                        sh.SetM(r, 2, r, 3, f.RelPath, "td.l.wrap" + z);
                        sh.SetM(r, 4, r, 5, c.ColName, "td.l.wrap" + z);
                        sh.SetM(r, 6, r, 9, hb.Label, "td.txt.l.wrap" + z);
                        sh.SetM(r, 10, r, 11, hb.Count, "td.int.r" + z);
                        sh.SetM(r, 12, r, 13, hb.Ratio, "td.pct1.r" + z);
                        sh.SetM(r, 14, r, lastCol, hb.CumRatio, "td.pct1.r" + z);
                        r++;
                        hIdx++;
                    }
                }
            }
            if (r > hFirst)
            {
                sh.DataBars.Add(new XlsxDataBar(XlsxBook.CRef(hFirst, 12) + ":" + XlsxBook.CRef(r - 1, 12), XlsxPalette.BarNavy, 1.0));
            }
            else
            {
                sh.SetM(r, 2, r, lastCol, "2 種類以上の異なる値を持つ数値列はありません。", "td.c");
            }
            sh.FreezeRows = hdr1Row;
            sh.PrintRows = "$" + hdr1Row + ":$" + hdr1Row;
        }

        static void BuildFileDetailSheet(XlsxSheet sh, FileDist f, string summarySheetName, int topN)
        {
            const int lastCol = 15; // B..P (14 cols)
            sh.SetWs(2, 6, 20, 13, 10, 9.5, 10, 9.5, 24, 9.5, 9.5, 9, 11.5, 11, 28);
            string sub = "相対パス: " + f.RelPath + "  ／  設定: " + f.DelimName + "区切り・引用符" + (f.Quoted ? "あり" : "なし") + "・" + f.EncLabel + "・" + f.Newline + "（" + f.SettingSource + "）";
            int r = SheetHeader(sh, f.FileName + " － データ分布詳細", sub, "", lastCol);

            // サマリーへ戻るリンク
            sh.SetM(3, 2, 3, 4, "← サマリーへ戻る", "link.s9");
            sh.Links.Add(new XlsxLink("B3", summarySheetName, "A1", "← サマリーへ戻る"));
            sh.SetM(3, 5, 3, lastCol, "判定: " + f.Judgment + "  ／  " + f.SummaryNotes, f.Judgment == "要確認" ? "note.wb" : (f.Judgment == "注意" ? "note.w" : "note.nv"));

            // 1. ファイル基本情報
            r = H2(sh, r, "ファイル基本情報", lastCol);
            KV(sh, r, 2, 3, 4, 8, "ファイルパス", f.FullPath, "kvv");
            KV(sh, r, 9, 10, 11, lastCol, "最終更新日時", f.LastWriteTime, "kvv.dt.c");
            sh.SetMinW(11, lastCol, 22.0);
            r++;
            KV(sh, r, 2, 3, 4, 8, "サイズ / 文字コード / 改行", Math.Round(f.FileSize / 1024.0, 1).ToString("#,##0.0", CultureInfo.InvariantCulture) + " KB ／ " + (string.IsNullOrEmpty(f.LoadError) ? (f.EncLabel + " ／ " + f.Newline) : "読込失敗"), "kvv");
            KV(sh, r, 9, 10, 11, lastCol, "データ行数 × 列数", f.DataRows.ToString("N0") + " 行 × " + f.ColCount.ToString("N0") + " 列", "kvv");
            r++;
            KV(sh, r, 2, 3, 4, 8, "全体空白セル / 空白率", f.EmptyCells.ToString("N0") + " / " + f.TotalCells.ToString("N0") + "（" + (f.EmptyRate * 100.0).ToString("0.00", CultureInfo.InvariantCulture) + "%）", f.EmptyRate >= 0.20 ? "kvv.w" : "kvv");
            KV(sh, r, 9, 10, 11, lastCol, "完全重複行 / 重複行率", f.DupRowCount.ToString("N0") + " 行（" + (f.DupRowRate * 100.0).ToString("0.0", CultureInfo.InvariantCulture) + "%）／ ユニーク行 " + f.DistinctRowCount.ToString("N0") + " 行", f.DupRowCount > 0 ? "kvv.w" : "kvv");
            r++;
            KV(sh, r, 2, 3, 4, 8, "JMeter チェック結果", "エラー " + f.JmErrors + " 件・警告 " + f.JmWarnings + " 件・情報 " + f.JmInfos + " 件", f.JmErrors > 0 ? "kvv.wb" : (f.JmWarnings > 0 ? "kvv.w" : "kvv.nv"));
            KV(sh, r, 9, 10, 11, lastCol, "読み込み設定の出どころ", f.SettingSource, "kvv");
            r += 2;

            if (!string.IsNullOrEmpty(f.LoadError))
            {
                sh.SetM(r, 2, r, lastCol, "読み込みエラー: " + f.LoadError, "td.l.wb.wrap");
                return;
            }

            // JMeter チェック詳細（問題がある場合）
            if (f.JmIssueLines.Count > 0)
            {
                r = H2(sh, r, "JMeter 読み込みチェック検出事項", lastCol);
                int lim = Math.Min(20, f.JmIssueLines.Count);
                for (int i = 0; i < lim; i++)
                {
                    string z = (i % 2 == 1) ? ".z" : "";
                    string line = f.JmIssueLines[i];
                    string st = line.StartsWith("[エラー]", StringComparison.Ordinal) ? "td.l.wrap.wb" : (line.StartsWith("[警告]", StringComparison.Ordinal) ? "td.l.wrap.w" : "td.l.wrap");
                    sh.SetM(r, 2, r, lastCol, line, st + z);
                    r++;
                }
                r++;
            }

            // 2. 列別分布サマリー表
            r = H2(sh, r, "列別データ分布サマリー（" + f.ColCount.ToString("N0") + " 列）", lastCol);
            string[] cHdr = new string[]
            {
                "列", "列名（変数名）", "推定型", "有効件数", "空白率", "ユニーク数", "ユニーク率",
                "最頻値（Mode）", "Top1占有率", "Top3占有率", "均等度", "分布特性", "文字長(最小/平均/最大)", "注意・所見"
            };
            int cHdrRow = r;
            for (int c = 0; c < cHdr.Length; c++) sh.SetC(r, 2 + c, cHdr[c], "th");
            sh.SetH(r, 26.0);
            r++;
            int cFirst = r;
            for (int ci = 0; ci < f.Columns.Count; ci++)
            {
                ColDist c = f.Columns[ci];
                string z = (ci % 2 == 1) ? ".z" : "";
                sh.SetC(r, 2, c.ColIndex + 1, "td.int.c" + z);
                sh.SetC(r, 3, c.ColName, "td.l.b.wrap" + z);
                sh.SetC(r, 4, c.InferredType, (c.InferredType == "空のみ" ? "td.c.wb" : (c.InferredType == "混在(数値/文字)" ? "td.c.w" : "td.c")) + z);
                sh.SetC(r, 5, c.NonEmptyCount, "td.int.r" + z);
                sh.SetC(r, 6, c.EmptyRate, (c.EmptyRate >= 1.0 ? "td.pct1.r.wb" : (c.EmptyRate >= 0.20 ? "td.pct1.r.w" : "td.pct1.r")) + z);
                sh.SetC(r, 7, c.DistinctCount, "td.int.r" + z);
                sh.SetC(r, 8, c.NonEmptyCount > 0 ? (object)c.UniqueRate : "－", c.NonEmptyCount > 0 ? ("td.pct1.r" + z) : ("td.c" + z));
                sh.SetC(r, 9, c.NonEmptyCount > 0 ? c.ModeValue : "－", "td.txt.l.wrap" + z);
                sh.SetC(r, 10, c.NonEmptyCount > 0 ? (object)c.Top1Rate : "－", c.NonEmptyCount > 0 ? (((c.DistinctCount >= 2 && c.Top1Rate >= 0.80) ? "td.pct1.r.w" : "td.pct1.r") + z) : ("td.c" + z));
                sh.SetC(r, 11, c.NonEmptyCount > 0 ? (object)c.Top3Rate : "－", c.NonEmptyCount > 0 ? ("td.pct1.r" + z) : ("td.c" + z));
                sh.SetC(r, 12, !double.IsNaN(c.NormEntropy) ? (object)c.NormEntropy : "－", !double.IsNaN(c.NormEntropy) ? ((c.NormEntropy < 0.50 ? "td.d3.r.w" : "td.d3.r") + z) : ("td.c" + z));
                sh.SetC(r, 13, c.DistLabel, DistLabelStyle(c.DistLabel, z));
                string lenText = c.NonEmptyCount > 0 ? (c.MinLen + " / " + c.AvgLen.ToString("0.0", CultureInfo.InvariantCulture) + " / " + c.MaxLen) : "－";
                sh.SetC(r, 14, lenText, "td.c" + z);
                sh.SetC(r, 15, c.NotesText, (c.HasWarning ? "td.l.wrap.wb" : (c.HasCaution ? "td.l.wrap.w" : "td.l.wrap")) + z);
                r++;
            }
            if (r > cFirst)
            {
                sh.DataBars.Add(new XlsxDataBar(XlsxBook.CRef(cFirst, 6) + ":" + XlsxBook.CRef(r - 1, 6), XlsxPalette.BarWarn, 1.0));
                sh.DataBars.Add(new XlsxDataBar(XlsxBook.CRef(cFirst, 8) + ":" + XlsxBook.CRef(r - 1, 8), XlsxPalette.BarNavy, 1.0));
            }
            r++;

            // 3. 列ごとの詳細分布（上位値頻度表 ＋ 数値ヒストグラム ＋ 代表列グラフ）
            if (f.DataRows > 0 && f.Columns.Count > 0)
            {
                r = H2(sh, r, "列ごとの詳細分布（出現頻度 Top " + topN + "・数値統計・ヒストグラム）", lastCol);
                int chartsAdded = 0;

                for (int ci = 0; ci < f.Columns.Count; ci++)
                {
                    ColDist c = f.Columns[ci];
                    string colTitle = "列 " + (c.ColIndex + 1) + ": " + c.ColName + "  [" + c.InferredType + " ／ " + c.DistLabel +
                        " ／ 有効 " + c.NonEmptyCount.ToString("N0") + " 件・ユニーク " + c.DistinctCount.ToString("N0") + " 種]";
                    if (c.IsDate && !string.IsNullOrEmpty(c.DateMinText))
                        colTitle += "  （期間: " + c.DateMinText + " ～ " + c.DateMaxText + "）";
                    r = H3(sh, r, colTitle, lastCol);

                    if (c.NonEmptyCount == 0)
                    {
                        sh.SetM(r, 2, r, lastCol, "この列は全行が空白です。", "td.l.wb");
                        r += 2;
                        continue;
                    }

                    // 左側 (B..I): 出現頻度 Top N 表
                    int blockTop = r;
                    sh.SetC(r, 2, "順位", "th");
                    sh.SetM(r, 3, r, 6, "値", "th");
                    sh.SetC(r, 7, "件数", "th");
                    sh.SetC(r, 8, "構成比", "th");
                    sh.SetC(r, 9, "累積比", "th");
                    sh.SetH(r, 22.0);
                    int freqHdrRow = r;
                    int fr = r + 1;
                    int freqFirstRow = fr;
                    for (int vi = 0; vi < c.TopValues.Count; vi++)
                    {
                        ValFreq vf = c.TopValues[vi];
                        string z = (vi % 2 == 1) ? ".z" : "";
                        sh.SetC(fr, 2, vi + 1, "td.int.c" + z);
                        sh.SetM(fr, 3, fr, 6, vf.DisplayValue, "td.txt.l.wrap" + z);
                        sh.SetC(fr, 7, vf.Count, "td.int.r" + z);
                        sh.SetC(fr, 8, vf.Ratio, "td.pct1.r" + z);
                        sh.SetC(fr, 9, vf.CumRatio, "td.pct1.r" + z);
                        fr++;
                    }
                    int freqDataLastRow = fr - 1;
                    if (c.OtherCount > 0)
                    {
                        sh.SetC(fr, 2, "他", "sub.c");
                        sh.SetM(fr, 3, fr, 6, "その他（" + c.OtherDistinctCount.ToString("N0") + " 種類）", "sub.l");
                        sh.SetC(fr, 7, c.OtherCount, "sub.int.r");
                        sh.SetC(fr, 8, c.OtherRatio, "sub.pct1.r");
                        sh.SetC(fr, 9, 1.0, "sub.pct1.r");
                        fr++;
                    }
                    sh.SetC(fr, 2, "", "tot.c");
                    sh.SetM(fr, 3, fr, 6, "有効値 合計", "tot.l");
                    sh.SetC(fr, 7, c.NonEmptyCount, "tot.int.r");
                    sh.SetC(fr, 8, 1.0, "tot.pct1.r");
                    sh.SetC(fr, 9, 1.0, "tot.pct1.r");
                    fr++;

                    if (freqDataLastRow >= freqFirstRow)
                        sh.DataBars.Add(new XlsxDataBar(XlsxBook.CRef(freqFirstRow, 8) + ":" + XlsxBook.CRef(freqDataLastRow, 8), XlsxPalette.BarNavy, 1.0));

                    int rightEnd = blockTop;

                    // 右側 (K..P): 数値列ならヒストグラム表＋要約統計、そうでなければ代表列の棒グラフ（最大4グラフ）
                    if (c.IsNumeric && c.NumericCount > 0)
                    {
                        int nr = blockTop;
                        sh.SetM(nr, 11, nr, 12, "数値統計項目", "th");
                        sh.SetC(nr, 13, "値", "th");
                        sh.SetC(nr, 14, "項目", "th");
                        sh.SetC(nr, 15, "値", "th");
                        nr++;
                        KV(sh, nr, 11, 12, 13, 13, "最小", c.NumMin, "kvv.d2.r");
                        KV(sh, nr, 14, 14, 15, 15, "最大", c.NumMax, "kvv.d2.r"); nr++;
                        KV(sh, nr, 11, 12, 13, 13, "25%tile (Q1)", c.NumQ1, "kvv.d2.r");
                        KV(sh, nr, 14, 14, 15, 15, "75%tile (Q3)", c.NumQ3, "kvv.d2.r"); nr++;
                        KV(sh, nr, 11, 12, 13, 13, "中央値 (50%)", c.NumMedian, "kvv.d2.r.b");
                        KV(sh, nr, 14, 14, 15, 15, "平均", c.NumMean, "kvv.d2.r"); nr++;
                        KV(sh, nr, 11, 12, 13, 13, "90%tile", c.NumP90, "kvv.d2.r");
                        KV(sh, nr, 14, 14, 15, 15, "95%tile", c.NumP95, "kvv.d2.r"); nr++;
                        KV(sh, nr, 11, 12, 13, 13, "標準偏差", c.NumStdDev, "kvv.d2.r");
                        KV(sh, nr, 14, 14, 15, 15, "IQR / 0 / 負", FormatNumOrDash(c.NumIqr, "#,##0.##") + " / " + c.ZeroCount + " / " + c.NegativeCount, "kvv.r"); nr++;

                        if (c.Histogram.Count > 0)
                        {
                            nr++;
                            int hHdr = nr;
                            sh.SetM(nr, 11, nr, 12, "ヒストグラム階級", "th");
                            sh.SetC(nr, 13, "件数", "th");
                            sh.SetC(nr, 14, "構成比", "th");
                            sh.SetC(nr, 15, "累積比", "th");
                            sh.SetH(nr, 22.0);
                            nr++;
                            int hStart = nr;
                            string[] hCats = new string[c.Histogram.Count];
                            double[] hVals = new double[c.Histogram.Count];
                            for (int bi = 0; bi < c.Histogram.Count; bi++)
                            {
                                HistBin hb = c.Histogram[bi];
                                string z = (bi % 2 == 1) ? ".z" : "";
                                sh.SetM(nr, 11, nr, 12, hb.Label, "td.txt.l.wrap" + z);
                                sh.SetC(nr, 13, hb.Count, "td.int.r" + z);
                                sh.SetC(nr, 14, hb.Ratio, "td.pct1.r" + z);
                                sh.SetC(nr, 15, hb.CumRatio, "td.pct1.r" + z);
                                hCats[bi] = hb.Label;
                                hVals[bi] = hb.Count;
                                nr++;
                            }
                            sh.DataBars.Add(new XlsxDataBar(XlsxBook.CRef(hStart, 14) + ":" + XlsxBook.CRef(nr - 1, 14), XlsxPalette.BarNavy, 1.0));

                            if (chartsAdded < 4)
                            {
                                int chTop = Math.Max(fr, nr) + 1;
                                XlsxChart hch = new XlsxChart();
                                hch.Type = "col";
                                hch.Title = c.ColName + " － 数値ヒストグラム";
                                hch.CatRef = XlsxBook.ARef(sh, hStart, 11, nr - 1, 11);
                                hch.Cats = hCats;
                                hch.YFmt = "#,##0";
                                XlsxChartSeries hs = new XlsxChartSeries();
                                hs.Name = "件数";
                                hs.NameRef = XlsxBook.ARef(sh, hHdr, 13, hHdr, 13);
                                hs.ValRef = XlsxBook.ARef(sh, hStart, 13, nr - 1, 13);
                                hs.Values = hVals;
                                hs.Color = XlsxPalette.Accent;
                                hch.Series.Add(hs);
                                sh.AddChart(2, chTop, 10, chTop + 12, hch);
                                chartsAdded++;
                                rightEnd = chTop + 12;
                            }
                            else rightEnd = nr;
                        }
                        else rightEnd = nr;
                    }
                    else if (chartsAdded < 4 && c.TopValues.Count >= 2 && c.DistinctCount < c.NonEmptyCount)
                    {
                        // カテゴリ分布の棒グラフを右側に配置（重複しないよう幅を明示）
                        int cn = c.TopValues.Count;
                        string[] vCats = new string[cn];
                        double[] vVals = new double[cn];
                        for (int vi = 0; vi < cn; vi++)
                        {
                            vCats[vi] = CsvAnalyzer.PreviewValue(c.TopValues[vi].DisplayValue, 24);
                            vVals[vi] = c.TopValues[vi].Count;
                        }
                        XlsxChart vch = new XlsxChart();
                        vch.Type = "bar";
                        vch.Title = c.ColName + " － 出現頻度 Top " + cn;
                        vch.CatRef = XlsxBook.ARef(sh, freqFirstRow, 3, freqDataLastRow, 3);
                        vch.Cats = vCats;
                        vch.YFmt = "#,##0";
                        XlsxChartSeries vs = new XlsxChartSeries();
                        vs.Name = "件数";
                        vs.NameRef = XlsxBook.ARef(sh, freqHdrRow, 7, freqHdrRow, 7);
                        vs.ValRef = XlsxBook.ARef(sh, freqFirstRow, 7, freqDataLastRow, 7);
                        vs.Values = vVals;
                        vs.Color = XlsxPalette.Accent;
                        vch.Series.Add(vs);
                        int chartH = Math.Max(11, cn + 3);
                        sh.AddChart(11, blockTop, lastCol + 1, blockTop + chartH, vch);
                        chartsAdded++;
                        rightEnd = blockTop + chartH;
                    }

                    r = Math.Max(fr, rightEnd) + 1;
                }
            }

            sh.FreezeRows = 4;
            sh.PrintRows = "$" + cHdrRow + ":$" + cHdrRow;
        }
    }

    // ------------------------------------------------------------------ フォルダ CSV 分布分析＋Excel 出力（別スレッド対応）
    public sealed class AnalyzeJob
    {
        public List<AnalyzeTarget> Targets = new List<AnalyzeTarget>();
        public AnalyzeOptions Options = new AnalyzeOptions();
        public volatile int Percent;
        public volatile string Status = "";
        public volatile bool Done;
        public volatile bool Cancel;
        public string Error;
        public FolderDist Result;

        public void Start()
        {
            Thread t = new Thread(Run);
            t.IsBackground = true;
            t.Start();
        }
        public void RunSync() { Run(); }
        void Run()
        {
            try
            {
                Status = "CSV ファイルを分析しています…";
                FolderDist fd = CsvAnalyzer.AnalyzeFolder(
                    Targets,
                    Options,
                    delegate(int p, string st) { Percent = p; Status = st; },
                    delegate { return Cancel; });
                if (Cancel) return;
                Result = fd;
                DistReportBuilder.BuildAndSave(
                    fd,
                    Options.OutPath,
                    delegate(int p, string st) { Percent = p; Status = st; },
                    delegate { return Cancel; });
                Status = "完了しました";
            }
            catch (Exception ex) { Error = ex.Message; }
            finally { Percent = 100; Done = true; }
        }
    }
}
'@

function Initialize-Core {
    if ('JmCsvEditor.CsvDoc' -as [type]) { return }
    Add-Type -AssemblyName System.Windows.Forms, System.Drawing, System.IO.Compression
    $zipAsm = [System.IO.Compression.ZipArchive].Assembly.Location
    $loaded = $false
    try {
        $baseDir = $env:LOCALAPPDATA
        if (-not $baseDir) { $baseDir = [IO.Path]::GetTempPath() }
        $cacheDir = Join-Path $baseDir 'JMeterCsvEditor\cache'
        $sha = [Security.Cryptography.SHA256]::Create()
        try {
            $keyText = $script:CoreSource + '|' + [Environment]::Version.ToString() + '|' + [IntPtr]::Size
            $hashBytes = $sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($keyText))
        } finally { $sha.Dispose() }
        $hex = -join ($hashBytes[0..7] | ForEach-Object { $_.ToString('x2') })
        $dll = Join-Path $cacheDir ('JmCsvEditor_' + $hex + '.dll')
        if (Test-Path -LiteralPath $dll -PathType Leaf) {
            [void][System.Reflection.Assembly]::LoadFrom($dll)
            if ('JmCsvEditor.CsvDoc' -as [type]) { return }
        }
        if (-not (Test-Path -LiteralPath $cacheDir)) { [void](New-Item -ItemType Directory -Path $cacheDir -Force) }
        $tmpDll = Join-Path $cacheDir ('.tmp_' + $hex + '_' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.dll')
        $cp = New-Object System.CodeDom.Compiler.CompilerParameters
        $cp.GenerateExecutable = $false
        $cp.GenerateInMemory = $false
        $cp.CompilerOptions = '/optimize+'
        $cp.OutputAssembly = $tmpDll
        [void]$cp.ReferencedAssemblies.Add('System.dll')
        [void]$cp.ReferencedAssemblies.Add('System.Core.dll')
        [void]$cp.ReferencedAssemblies.Add('System.Windows.Forms.dll')
        [void]$cp.ReferencedAssemblies.Add('System.Drawing.dll')
        [void]$cp.ReferencedAssemblies.Add($zipAsm)
        $provider = New-Object Microsoft.CSharp.CSharpCodeProvider
        try {
            $res = $provider.CompileAssemblyFromSource($cp, $script:CoreSource)
            if ($res.Errors.HasErrors) {
                $msgs = @($res.Errors | Where-Object { -not $_.IsWarning } | Select-Object -First 5 | ForEach-Object { "Line $($_.Line): $($_.ErrorText)" })
                throw ('C# compile error: ' + ($msgs -join '; '))
            }
        } finally { $provider.Dispose() }
        try {
            if (-not (Test-Path -LiteralPath $dll -PathType Leaf)) { [IO.File]::Move($tmpDll, $dll) }
            else { Remove-Item -LiteralPath $tmpDll -Force -ErrorAction SilentlyContinue }
        } catch {
            Remove-Item -LiteralPath $tmpDll -Force -ErrorAction SilentlyContinue
        }
        if (Test-Path -LiteralPath $dll -PathType Leaf) {
            [void][System.Reflection.Assembly]::LoadFrom($dll)
            $loaded = [bool]('JmCsvEditor.CsvDoc' -as [type])
            try {
                Get-ChildItem -LiteralPath $cacheDir -Filter 'JmCsvEditor_*.dll' -File -ErrorAction SilentlyContinue |
                    Where-Object { $_.FullName -ne $dll } |
                    Remove-Item -Force -ErrorAction SilentlyContinue
            } catch { }
        }
    } catch { $loaded = $false }
    if (-not $loaded) {
        $cpMem = New-Object System.CodeDom.Compiler.CompilerParameters
        $cpMem.GenerateExecutable = $false
        $cpMem.GenerateInMemory = $true
        $cpMem.CompilerOptions = '/optimize+'
        [void]$cpMem.ReferencedAssemblies.Add('System.dll')
        [void]$cpMem.ReferencedAssemblies.Add('System.Core.dll')
        [void]$cpMem.ReferencedAssemblies.Add('System.Windows.Forms.dll')
        [void]$cpMem.ReferencedAssemblies.Add('System.Drawing.dll')
        [void]$cpMem.ReferencedAssemblies.Add($zipAsm)
        Add-Type -TypeDefinition $script:CoreSource -CompilerParameters $cpMem -Language CSharp
    }
}

function Show-Usage {
    $t = @"
$($script:ToolName) v$($script:ToolVersion)
JMeter の CSV Data Set Config が読み込む CSV / TSV のテストデータを、安全に編集する画面アプリです。

使い方:
  jmeter_csv_editor.bat                          画面を開く（ファイルはメニュー・ドラッグ＆ドロップで開く）
  jmeter_csv_editor.bat <ファイル>               ファイルを開く（.bat にファイルをドラッグ＆ドロップしても開きます）
  jmeter_csv_editor.bat <ファイル> -ReadOnly     読み取り専用で開く
  jmeter_csv_editor.bat -Check <ファイル> [オプション]
                                                 画面を出さずに、JMeter での読み込みを確認する（終了コード:
                                                 0 = 問題なし / 1 = 警告あり / 2 = エラーあり / 3 = 読み込めない）
  jmeter_csv_editor.bat -Analyze <フォルダ> [オプション]
                                                 画面を出さずに、指定フォルダ配下の CSV のデータ分布を分析し
                                                 Excel ファイル（.xlsx）に出力する（単一 CSV ファイル指定も可）
  jmeter_csv_editor.bat -AutoAdd <ファイル> -Column <列名または列番号> -Count <行数> [生成オプション]
                                                 画面を出さずに、指定行数分を自動追加する（指定列以外は空白）
  jmeter_csv_editor.bat -UpdateColumn <ファイル> -Column <列名または列番号> [生成オプション]
                                                 画面を出さずに、既存行の指定列を一括更新する（他列は維持）

共通の読み込みオプション（指定しない項目は、JMX の CSV Data Set → 拡張子 の順に決めます）:
  -Jmx <JMX>              設定を読む JMX（省略時は、ファイルのフォルダとその 2 つ上までの .jmx から探す）
  -DataSet <名前>         JMX の中の CSV Data Set の名前（testname）
  -Delimiter <文字>       区切り文字（\t = タブ）
  -Quoted true|false      引用符を解釈する（quotedData）
  -VariableNames <名前>   変数名（カンマ区切り。空欄 = 1 行目）
  -IgnoreFirstLine true|false
  -FileEncoding <名前>    JMeter が読む文字コード（UTF-8 など）
  -ReportJson <ファイル>  -Check / -Analyze の結果を JSON で保存する

-Analyze（フォルダ配下 CSV データ分布分析・Excel 出力）のオプション:
  -OutPath <ファイル>     出力する Excel (.xlsx) のパス（省略時は対象フォルダ内に日時付きで出力）
  -NoRecurse              サブフォルダを検索しない（既定は配下のサブフォルダも含めて再帰検索）
  -IncludeTsv             CSV (*.csv) に加えて TSV (*.tsv) も分析対象に含める
  -TopN <数>              各列の頻度上位に表示する値の数（1～100。既定: 10）
  -MaxSheets <数>         個別 CSV 詳細シートの上限数（0 = サマリーと一覧シートのみ。既定: 30）

-AutoAdd / -UpdateColumn のオプション:
  -Column <名前|番号>     対象の列（変数名または 1 始まりの列番号。必須）
  -Pattern <種別>         seq（連番・既定）/ prefix-seq（固定文字列+連番）/ random（ランダム文字列）/
                          list（複数文字列の繰り返し）/ range（範囲数値の繰り返し）/ fixed（固定文字列）
  -Count <数>             追加する行数（-AutoAdd 用。既定: 10）
  -Position <位置>        挿入位置: end（末尾・既定）/ start（先頭）/ 1 始まりのデータ行番号
  -Start <数値>           開始値（seq / prefix-seq / range。既定: 1）
  -End <数値>             終了値（range。既定: 10）
  -Step <数値>            増分・ステップ（seq / prefix-seq / range。既定: 1）
  -Pad <桁数>             ゼロ埋め桁数（0 = なし。例: 4 → 0001）
  -Prefix <文字列>        先頭に付ける固定文字列（prefix-seq / random / range）
  -Suffix <文字列>        末尾に付ける固定文字列（prefix-seq / random / range）
  -Length <文字数>        ランダム文字列の文字数（最小。既定: 8）
  -MaxLength <文字数>     ランダム文字列の最大文字数（0 = Length と同じ）
  -Charset <種別>         alnum / lower-num / upper-num / alpha / lower / upper / digits /
                          hex-lower / hex-upper / uuid / custom
  -CustomChars <文字列>   -Charset custom のときに使う文字一覧
  -Unique                 重複しない値を生成する（random）
  -Seed <文字列>          乱数シード（指定すると同じ結果を再現）
  -Values <文字列>        list の候補文字列（区切りは -ValuesSep）、または fixed の固定値
  -ValuesSep <区切り>     -Values の区切り文字（既定: , / \t や \n も指定可）
  -ValuesFile <ファイル>  list の候補を 1 行 1 件で読むテキストファイル
  -KeepEmpty              list で空の候補も含める
  -RepeatEach <回数>      同じ値を連続して出力する回数（既定: 1）
  -Order <順>             list / range の順序: cycle（先頭へ戻る）/ bounce（往復）/ random（ランダム）
  -RowStart <行>          更新対象の開始データ行（1 始まり。-UpdateColumn 用）
  -RowEnd <行>            更新対象の終了データ行（1 始まり。-UpdateColumn 用）
  -UpdateMode <条件>      all（すべて上書き・既定）/ blank（空白セルのみ）/ nonblank（値があるセルのみ）
  -OutPath <ファイル>     別名で保存する出力先（省略時は上書き保存）
  -NoBackup               上書き保存時のバックアップを作成しない
"@
    Write-Host $t
}

# ----------------------------------------------------------------------------- JMX の CSV Data Set の設定
function Expand-JMeterValue([string]$s) {
    # ${__P(名前,既定値)} / ${__property(名前,,既定値)} を既定値に置き換える（-J で値を渡さないときに JMeter が使う値）
    if ($null -eq $s) { return '' }
    $unesc = { param($v) [regex]::Replace($v.Trim(), '\\([,\\])', '$1') }
    $r = [regex]::Replace($s, '\$\{__P\(\s*[^,()]*?\s*,([^()]*)\)\}', { param($m) & $unesc $m.Groups[1].Value })
    $r = [regex]::Replace($r, '\$\{__property\(\s*[^,()]*?\s*,[^,()]*,([^()]*)\)\}', { param($m) & $unesc $m.Groups[1].Value })
    return $r
}
function Get-JmxOwnerPath($el) {
    # JMX の要素の位置（テスト計画 › スレッドグループ › …）
    $names = New-Object System.Collections.Generic.List[string]
    $ht = $el.ParentNode
    while ($null -ne $ht -and $ht.Name -eq 'hashTree') {
        $owner = $ht.PreviousSibling
        while ($null -ne $owner -and $owner.NodeType -ne [System.Xml.XmlNodeType]::Element) { $owner = $owner.PreviousSibling }
        if ($null -eq $owner) { break }
        $tn = $owner.GetAttribute('testname')
        if ($tn) { $names.Insert(0, $tn) }
        $ht = $owner.ParentNode
    }
    return ($names -join ' › ')
}
function Read-JmxDataSets([string]$jmxPath) {
    $list = New-Object System.Collections.Generic.List[object]
    $xs = New-Object System.Xml.XmlReaderSettings
    $xs.DtdProcessing = [System.Xml.DtdProcessing]::Ignore
    $xs.XmlResolver = $null
    $full = [IO.Path]::GetFullPath($jmxPath)
    $reader = [System.Xml.XmlReader]::Create($full, $xs)
    try {
        $doc = New-Object System.Xml.XmlDocument
        $doc.Load($reader)
    } finally { $reader.Dispose() }
    $jmxDir = [IO.Path]::GetDirectoryName($full)
    $i = 0
    foreach ($el in $doc.SelectNodes('//CSVDataSet')) {
        $p = @{}
        foreach ($c in $el.ChildNodes) {
            if ($c.NodeType -eq [System.Xml.XmlNodeType]::Element) { $n = $c.GetAttribute('name'); if ($n) { $p[$n] = $c.InnerText } }
        }
        $fileRaw = [string]$p['filename']
        $file = (Expand-JMeterValue $fileRaw).Trim()
        $resolved = $null
        if ($file -and $file -notmatch '\$\{') {
            # JMeter は相対パスを JMX のフォルダから探す
            $f2 = $file.Replace('/', '\')
            try {
                if ($f2 -match '^(\\|[A-Za-z]:)') { $resolved = [IO.Path]::GetFullPath($f2) }
                else { $resolved = [IO.Path]::GetFullPath([IO.Path]::Combine($jmxDir, $f2)) }
            } catch { $resolved = $null }
        }
        $list.Add([pscustomobject]@{
                Jmx             = $full
                JmxName         = [IO.Path]::GetFileName($full)
                Index           = $i
                TestName        = [string]$el.GetAttribute('testname')
                Enabled         = ($el.GetAttribute('enabled') -ne 'false')
                Tree            = (Get-JmxOwnerPath $el)
                FileRaw         = $fileRaw
                File            = $file
                Resolved        = $resolved
                Delimiter       = (Expand-JMeterValue ([string]$p['delimiter']))
                FileEncoding    = (Expand-JMeterValue ([string]$p['fileEncoding']))
                VariableNames   = (Expand-JMeterValue ([string]$p['variableNames']))
                IgnoreFirstLine = ([string]$p['ignoreFirstLine'] -eq 'true')
                Quoted          = ([string]$p['quotedData'] -eq 'true')
                Recycle         = ([string]$p['recycle'] -ne 'false')
                StopThread      = ([string]$p['stopThread'] -eq 'true')
                ShareMode       = [string]$p['shareMode']
            })
        $i++
    }
    return $list.ToArray()
}
function Find-JmxDataSets([string]$csvFull) {
    # ファイルのフォルダ・その親・さらにその親の .jmx から、このファイルを読む CSV Data Set を探す
    $res = New-Object System.Collections.Generic.List[object]
    $dirs = New-Object System.Collections.Generic.List[string]
    $d = [IO.Path]::GetDirectoryName($csvFull)
    for ($k = 0; $k -lt 3 -and $d; $k++) { $dirs.Add($d); $d = [IO.Path]::GetDirectoryName($d) }
    $count = 0
    foreach ($dir in $dirs) {
        $files = @()
        try { $files = @(Get-ChildItem -LiteralPath $dir -Filter '*.jmx' -File -ErrorAction Stop | Where-Object { $_.Length -lt 64MB } | Sort-Object Name) } catch { continue }
        foreach ($f in $files) {
            if ($count -ge 30) { break }
            $count++
            try { $sets = @(Read-JmxDataSets $f.FullName) } catch { continue }
            foreach ($s in $sets) { if ($s.Resolved -and [string]::Equals($s.Resolved, $csvFull, [StringComparison]::OrdinalIgnoreCase)) { $res.Add($s) } }
        }
    }
    return $res.ToArray()
}
function ConvertTo-ReadSettings($ds) {
    $s = New-Object JmCsvEditor.ReadSettings
    $s.Delimiter = [string]$ds.Delimiter
    $s.Quoted = [bool]$ds.Quoted
    $s.VariableNames = [string]$ds.VariableNames
    $s.IgnoreFirstLine = [bool]$ds.IgnoreFirstLine
    $s.FileEncoding = [string]$ds.FileEncoding
    $s.Recycle = [bool]$ds.Recycle
    $s.StopThread = [bool]$ds.StopThread
    $s.ShareMode = [string]$ds.ShareMode
    return $s
}
function Get-SettingsKey($s) { return ($s.Delimiter, $s.Quoted, $s.VariableNames, $s.IgnoreFirstLine, $s.FileEncoding) -join "`n" }
function New-DefaultSettings([string]$path) {
    # JMX が見つからないときの設定: .tsv はタブ区切り・引用符なし、.csv はカンマ区切り・引用符あり（jmeter_api_tool の生成と同じ）。
    # それ以外の拡張子は 1 行目のタブ・カンマの数で決める
    $s = New-Object JmCsvEditor.ReadSettings
    $ext = ''
    if ($path) { $ext = [IO.Path]::GetExtension($path).ToLowerInvariant() }
    if ($ext -eq '.tsv' -or $ext -eq '.tab') { $s.Delimiter = '\t'; $s.Quoted = $false }
    elseif ($ext -ne '.csv' -and $path -and (Test-Path -LiteralPath $path -PathType Leaf)) {
        try {
            $fs = New-Object IO.FileStream($path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
            try { $buf = New-Object byte[] 8192; $n = $fs.Read($buf, 0, $buf.Length) } finally { $fs.Dispose() }
            $head = [Text.Encoding]::UTF8.GetString($buf, 0, $n)
            $line = ($head -split "`r`n|`n|`r", 2)[0]
            if ($line.Split("`t").Count -gt $line.Split(',').Count) { $s.Delimiter = '\t'; $s.Quoted = $false }
        } catch { }
    }
    return $s
}
function Get-LinkText($link) {
    if ($null -eq $link) { return '' }
    $t = $link.JmxName
    if ($link.Tree) { $t += ' › ' + $link.Tree }
    return $t + ' › ' + $link.TestName
}

# ----------------------------------------------------------------------------- 画面を出さない確認・一括生成（-Check / -AutoAdd / -UpdateColumn）
function Resolve-UserPath([string]$p) {
    if ([string]::IsNullOrWhiteSpace($p)) { return $null }
    $p = $p.Trim().Trim('"')
    if ($p -match '^(\\\\|[A-Za-z]:)') { return [IO.Path]::GetFullPath($p) }
    return [IO.Path]::GetFullPath([IO.Path]::Combine((Get-Location).ProviderPath, $p))
}
function Get-CanonicalPathKey([string]$p) {
    $full = Resolve-UserPath $p
    if (-not $full) { return '' }
    $norm = $full.Replace('/', '\')
    if ($norm.Length -gt 3 -and -not ($norm.StartsWith('\\') -and $norm.TrimEnd('\').IndexOf('\', 2) -lt 0)) {
        $norm = $norm.TrimEnd('\')
    }
    return $norm.ToLowerInvariant()
}
function Find-OutputPathCollision($inputItems, $outputItems) {
    $inMap = @{}
    foreach ($it in $inputItems) {
        if ($null -eq $it -or -not $it.Path) { continue }
        $k = Get-CanonicalPathKey $it.Path
        if ($k -and -not $inMap.ContainsKey($k)) { $inMap[$k] = $it }
    }
    $outSeen = @{}
    foreach ($o in $outputItems) {
        if ($null -eq $o -or -not $o.Path) { continue }
        $k = Get-CanonicalPathKey $o.Path
        if (-not $k) { continue }
        if (Test-Path -LiteralPath $o.Path -PathType Container) {
            return ('出力先（' + $o.Label + '）に既存のフォルダは指定できません: ' + $o.Path)
        }
        if ($inMap.ContainsKey($k)) {
            $hit = $inMap[$k]
            return ('出力先（' + $o.Label + '）が' + $hit.Label + 'と衝突するため書き込みを中止しました: ' + $o.Path + '（対象: ' + $hit.Path + '）')
        }
        if ($outSeen.ContainsKey($k)) {
            $prev = $outSeen[$k]
            return ('出力先どうしが衝突するため書き込みを中止しました: ' + $prev.Label + ' と ' + $o.Label + ' が同じパスを指定しています（' + $o.Path + '）')
        }
        $outSeen[$k] = $o
    }
    return $null
}
function Write-Utf8TextAtomic([string]$targetPath, [string]$text) {
    $full = [IO.Path]::GetFullPath($targetPath)
    $dir = [IO.Path]::GetDirectoryName($full)
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { [void][IO.Directory]::CreateDirectory($dir) }
    $bytes = (New-Object Text.UTF8Encoding($false)).GetBytes($text)
    $tmp = Join-Path $(if ($dir) { $dir } else { '.' }) ('.' + [IO.Path]::GetFileName($full) + '.' + [guid]::NewGuid().ToString('N') + '.tmp')
    try {
        $fs = New-Object IO.FileStream($tmp, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
        try { $fs.Write($bytes, 0, $bytes.Length); $fs.Flush($true) } finally { $fs.Dispose() }
        if ([IO.File]::Exists($full)) {
            [JmCsvEditor.SafeFile]::Replace($tmp, $full)
        } else {
            [IO.File]::Move($tmp, $full)
        }
    } catch {
        if ([IO.File]::Exists($tmp)) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
        throw
    }
}
function Write-Line([string]$text, [string]$color = '') {
    if ($color) { Write-Host $text -ForegroundColor $color } else { Write-Host $text }
}
function Get-FillItemsFromText([string]$text, [string]$sepMode, [bool]$keepEmpty) {
    if ($null -eq $text) { $text = '' }
    $raw = @()
    if ($sepMode -eq 'lines') {
        $t = $text
        if ($t.EndsWith("`r`n")) { $t = $t.Substring(0, $t.Length - 2) }
        elseif ($t.EndsWith("`n") -or $t.EndsWith("`r")) { $t = $t.Substring(0, $t.Length - 1) }
        if ($t.Length -gt 0 -or $keepEmpty) {
            if ($t.Length -eq 0 -and $text.Length -eq 0) { $raw = @() }
            else { $raw = [regex]::Split($t, "`r`n|`n|`r") }
        }
    } else {
        $delim = $sepMode
        if ($delim -eq '\t') { $delim = "`t" }
        elseif ($delim -eq '\n') { $delim = "`n" }
        if ([string]::IsNullOrEmpty($delim)) { $delim = ',' }
        if ($text.Length -gt 0) { $raw = $text.Split([string[]]@($delim), [StringSplitOptions]::None) }
    }
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($x in $raw) {
        if ($keepEmpty -or $x.Length -gt 0) { $list.Add([string]$x) }
    }
    return , $list.ToArray()
}
function Resolve-ColumnIndex($doc, [string]$colSpec) {
    if ($null -eq $doc -or [string]::IsNullOrWhiteSpace($colSpec)) { return -1 }
    $q = $colSpec.Trim()
    $names = @($doc.VarNames)
    for ($i = 0; $i -lt $names.Count; $i++) { if ($names[$i] -ceq $q) { return $i } }
    for ($i = 0; $i -lt $names.Count; $i++) { if ([string]::Equals($names[$i], $q, [StringComparison]::OrdinalIgnoreCase)) { return $i } }
    $n = 0
    $maxCol = [Math]::Max(1, [Math]::Max($doc.ColumnCount, $names.Count))
    if ([int]::TryParse($q, [ref]$n) -and $n -ge 1 -and $n -le $maxCol) { return ($n - 1) }
    return -1
}
function Resolve-CliReadSettings([string]$full) {
    $bp = $script:BoundParams
    $settings = New-DefaultSettings $full
    $source = '拡張子から推定（このファイルを読む CSV Data Set が JMX に見つかりません）'
    $sets = $null
    $usedJmx = New-Object System.Collections.Generic.List[string]
    if ($Jmx) {
        $jf = Resolve-UserPath $Jmx
        if (-not (Test-Path -LiteralPath $jf -PathType Leaf)) { Write-Line ('[ERROR] JMX が見つかりません: ' + $jf) Red; return @{ Ok = $false; Code = 3 } }
        $usedJmx.Add($jf)
        try { $all = @(Read-JmxDataSets $jf) }
        catch { Write-Line ('[ERROR] JMX を読み込めません: ' + $jf + '（' + $_.Exception.Message + '）') Red; return @{ Ok = $false; Code = 3 } }
        if ($DataSet) {
            $sets = @($all | Where-Object { $_.TestName -eq $DataSet })
            if ($sets.Count -eq 0) { Write-Line ('[WARN] JMX に指定された名前の CSV Data Set がありません: ' + $DataSet + '（' + $jf + '）') Yellow }
        } else {
            $sets = @($all | Where-Object { $_.Resolved -and [string]::Equals($_.Resolved, $full, [StringComparison]::OrdinalIgnoreCase) })
            if ($sets.Count -eq 0 -and $all.Count -eq 1) { $sets = @($all[0]) }
            if ($sets.Count -eq 0) { Write-Line ('[WARN] JMX に、このファイルを読む CSV Data Set がありません（-DataSet で名前を指定できます）: ' + $jf) Yellow }
        }
    } else {
        $sets = @(Find-JmxDataSets $full)
        if ($DataSet) { $sets = @($sets | Where-Object { $_.TestName -eq $DataSet }) }
    }
    if ($sets.Count -gt 0) {
        $pick = @($sets | Where-Object { $_.Enabled })
        if ($pick.Count -eq 0) { $pick = $sets }
        $ds = $pick[0]
        if ($ds.Jmx -and -not $usedJmx.Contains([string]$ds.Jmx)) { $usedJmx.Add([string]$ds.Jmx) }
        $settings = ConvertTo-ReadSettings $ds
        $source = 'JMX ' + (Get-LinkText $ds)
        $keys = @($sets | ForEach-Object { Get-SettingsKey $_ } | Select-Object -Unique)
        if ($keys.Count -gt 1) { $source += '（設定の異なる CSV Data Set がほかにもあります。-DataSet で選べます）' }
    }
    $over = @()
    if ($bp.ContainsKey('Delimiter')) { $settings.Delimiter = $Delimiter; $over += '区切り文字' }
    if ($bp.ContainsKey('Quoted')) { $settings.Quoted = ($Quoted -eq 'true'); $over += '引用符' }
    if ($bp.ContainsKey('VariableNames')) { $settings.VariableNames = $VariableNames; $over += '変数名' }
    if ($bp.ContainsKey('IgnoreFirstLine')) { $settings.IgnoreFirstLine = ($IgnoreFirstLine -eq 'true'); $over += '1 行目' }
    if ($bp.ContainsKey('FileEncoding')) { $settings.FileEncoding = $FileEncoding; $over += '文字コード' }
    if ($over.Count -gt 0) { $source += '・コマンドで指定: ' + ($over -join '・') }
    return @{ Ok = $true; Settings = $settings; Source = $source; UsedJmx = $usedJmx.ToArray() }
}
function Invoke-CheckMode {
    $full = Resolve-UserPath $Path
    if (-not $full) { Write-Line '[ERROR] -Check の後に、確認するファイルを指定してください（例: -Check data\testdata.csv）' Red; return 3 }
    if (-not (Test-Path -LiteralPath $full -PathType Leaf)) { Write-Line ('[ERROR] ファイルが見つかりません: ' + $full) Red; return 3 }
    $rs = Resolve-CliReadSettings $full
    if (-not $rs.Ok) { return $rs.Code }
    $settings = $rs.Settings
    $source = $rs.Source

    $jOut = $null
    if ($ReportJson) {
        $jOut = Resolve-UserPath $ReportJson
        $inItems = New-Object System.Collections.Generic.List[object]
        $inItems.Add(@{ Label = '入力ファイル'; Path = $full })
        foreach ($jp in @($rs.UsedJmx)) { if ($jp) { $inItems.Add(@{ Label = '参照 JMX'; Path = $jp }) } }
        $colErr = Find-OutputPathCollision $inItems @(@{ Label = '-ReportJson'; Path = $jOut })
        if ($colErr) { Write-Line ('[ERROR] ' + $colErr) Red; return 3 }
    }

    $job = New-Object JmCsvEditor.LoadJob
    $job.Path = $full
    $job.S = $settings
    $job.RunSync()
    if ($job.Error) { Write-Line ('[ERROR] 読み込めません: ' + $job.Error) Red; return 3 }
    $doc = $job.Result
    $out = $doc.Build($false, $null, $null)
    $cr = [JmCsvEditor.Validator]::Run($doc, $out)
    $off = $doc.HeaderOffset
    $nl = switch ($doc.Newline) { "`n" { 'LF' } "`r" { 'CR' } default { 'CRLF' } }

    Write-Line ($script:ToolName + ' v' + $script:ToolVersion + ' - JMeter での読み込みの確認')
    Write-Line ('ファイル    : ' + $full + '（' + [JmCsvEditor.Codec]::EncLabel($doc.EncKey) + '・' + $nl + '・' + $doc.Recs.Count.ToString('N0') + ' 件）')
    Write-Line ('読み込み設定: ' + $settings.Describe())
    Write-Line ('設定の出どころ: ' + $source)
    $names = @($cr.Names)
    Write-Line ('変数名      : ' + ($(if ($names.Count) { $names -join ', ' } else { '（なし）' })) + '（' + $names.Count + ' 個）')
    Write-Line ('データ      : ' + $cr.EmuCount.ToString('N0') + ' 回分（1 周目）')
    Write-Line ''
    foreach ($i in $cr.Issues) {
        $color = switch ($i.Level) { 2 { 'Red' } 1 { 'Yellow' } default { '' } }
        Write-Line ('[' + $i.LevelText + '] ' + $i.Title + ' - ' + $i.Where($off) + $(if ($i.Count -gt 1) { '（' + $i.Count.ToString('N0') + ' 件）' } else { '' })) $color
        if ($i.Detail) { Write-Line ('    ' + $i.Detail) }
        if ($i.FixCode) { Write-Line ('    修正案: ' + $i.FixText + '（画面で保存するときに選べます）') }
    }
    if ($cr.Issues.Count -eq 0) { Write-Line '問題は見つかりませんでした。' Green }
    Write-Line ''
    Write-Line ('結果: エラー ' + $cr.Errors + ' 件・警告 ' + $cr.Warnings + ' 件・情報 ' + $cr.Infos + ' 件')

    if ($ReportJson) {
        $rows = New-Object System.Collections.Generic.List[object]
        $lim = [Math]::Min($cr.Emu.Count, 5000)
        for ($k = 0; $k -lt $lim; $k++) { $e = $cr.Emu[$k]; $rows.Add([ordered]@{ line = $e.Line; values = @($e.Values); error = $e.Error }) }
        $issues = New-Object System.Collections.Generic.List[object]
        foreach ($i in $cr.Issues) {
            $locs = New-Object System.Collections.Generic.List[object]
            foreach ($l in $i.Locs) { if ($locs.Count -ge 1000) { break }; $locs.Add([ordered]@{ rec = $l.Rec; dataRow = $(if ($l.Rec -ge $off) { $l.Rec - $off + 1 } else { 0 }); col = $l.Col; line = $l.Line; note = $l.Note }) }
            $issues.Add([ordered]@{ level = $i.Level; code = $i.Code; title = $i.Title; detail = $i.Detail; fixCode = $i.FixCode; fixText = $i.FixText; fixDefault = $i.FixDefault; count = $i.Count; locations = $locs })
        }
        $rep = [ordered]@{
            tool = $script:ToolVersion; file = $full; encoding = $doc.EncKey; newline = $nl; records = $doc.Recs.Count
            settings = [ordered]@{ delimiter = $settings.Delimiter; quoted = $settings.Quoted; variableNames = $settings.VariableNames; ignoreFirstLine = $settings.IgnoreFirstLine; fileEncoding = $settings.FileEncoding }
            source = $source; names = $names; fatal = $cr.Fatal; dataLine = $cr.DataLine; rows = $rows; issues = $issues
            errors = $cr.Errors; warnings = $cr.Warnings; infos = $cr.Infos
        }
        $json = $rep | ConvertTo-Json -Depth 8
        try {
            Write-Utf8TextAtomic $jOut $json
        } catch {
            Write-Line ('[ERROR] JSON レポートに書き込めません: ' + $jOut + '（' + $_.Exception.Message + '）') Red
            return 3
        }
    }
    if ($cr.Errors -gt 0) { return 2 }
    if ($cr.Warnings -gt 0) { return 1 }
    return 0
}
function Invoke-BatchFillMode {
    $bp = $script:BoundParams
    if ($AutoAdd -and $UpdateColumn) {
        Write-Line '[ERROR] -AutoAdd と -UpdateColumn は同時に指定できません。' Red
        return 3
    }
    $modeLabel = $(if ($AutoAdd) { '-AutoAdd' } else { '-UpdateColumn' })
    $full = Resolve-UserPath $Path
    if (-not $full) { Write-Line ('[ERROR] ' + $modeLabel + ' の後に、対象のファイルを指定してください。') Red; return 3 }
    if (-not (Test-Path -LiteralPath $full -PathType Leaf)) { Write-Line ('[ERROR] ファイルが見つかりません: ' + $full) Red; return 3 }
    $rs = Resolve-CliReadSettings $full
    if (-not $rs.Ok) { return $rs.Code }

    $job = New-Object JmCsvEditor.LoadJob
    $job.Path = $full
    $job.S = $rs.Settings
    $job.RunSync()
    if ($job.Error) { Write-Line ('[ERROR] 読み込めません: ' + $job.Error) Red; return 3 }
    $doc = $job.Result

    $col = Resolve-ColumnIndex $doc $Column
    if ($col -lt 0) {
        $avail = @()
        $names = @($doc.VarNames)
        $maxCol = [Math]::Max($doc.ColumnCount, $names.Count)
        for ($k = 0; $k -lt $maxCol; $k++) {
            $nm = $(if ($k -lt $names.Count -and $names[$k]) { $names[$k] } else { '（変数なし）' })
            $avail += (([string]($k + 1)) + ':' + $nm)
        }
        Write-Line ('[ERROR] -Column の指定が不正か見つかりません: ' + $Column) Red
        if ($avail.Count -gt 0) { Write-Line ('    利用可能な列: ' + ($avail -join ', ')) }
        return 3
    }
    $colName = $(if ($col -lt $doc.VarNames.Length -and $doc.VarNames[$col]) { $doc.VarNames[$col] } else { ([string]($col + 1)) + '列目' })

    $spec = New-Object JmCsvEditor.FillSpec
    $spec.Pattern = $Pattern.Trim().ToLowerInvariant()
    $spec.Start = $Start
    $spec.End = $End
    $spec.Step = $Step
    $spec.PadWidth = $Pad
    $spec.Prefix = $Prefix
    $spec.Suffix = $Suffix
    $spec.MinLength = $Length
    $spec.MaxLength = $(if ($MaxLength -gt 0) { $MaxLength } else { $Length })
    $spec.Charset = $Charset
    $spec.CustomChars = $CustomChars
    $spec.Unique = [bool]$Unique
    $spec.Seed = $Seed
    $spec.RepeatEach = $RepeatEach
    $spec.Order = $Order

    if ($spec.Pattern -eq 'list') {
        if ($ValuesFile) {
            $vf = Resolve-UserPath $ValuesFile
            if (-not (Test-Path -LiteralPath $vf -PathType Leaf)) { Write-Line ('[ERROR] 候補ファイルが見つかりません: ' + $vf) Red; return 3 }
            try { $dec = [JmCsvEditor.Codec]::Decode([IO.File]::ReadAllBytes($vf), '') }
            catch { Write-Line ('[ERROR] 候補ファイルを読み込めません: ' + $vf + '（' + $_.Exception.Message + '）') Red; return 3 }
            $spec.Items = [string[]](Get-FillItemsFromText $dec.Text 'lines' ([bool]$KeepEmpty))
        } else {
            $spec.Items = [string[]](Get-FillItemsFromText $Values $ValuesSep ([bool]$KeepEmpty))
        }
    } elseif ($spec.Pattern -eq 'fixed') {
        if ($ValuesFile) {
            $vf = Resolve-UserPath $ValuesFile
            if (-not (Test-Path -LiteralPath $vf -PathType Leaf)) { Write-Line ('[ERROR] ファイルが見つかりません: ' + $vf) Red; return 3 }
            try { $dec = [JmCsvEditor.Codec]::Decode([IO.File]::ReadAllBytes($vf), '') }
            catch { Write-Line ('[ERROR] ファイルを読み込めません: ' + $vf + '（' + $_.Exception.Message + '）') Red; return 3 }
            $spec.FixedValue = $dec.Text
        } elseif ($bp.ContainsKey('Values')) {
            $spec.FixedValue = $Values
        } elseif ($bp.ContainsKey('Prefix')) {
            $spec.FixedValue = $Prefix
        } else {
            $spec.FixedValue = ''
        }
    }

    $fr = $null
    if ($AutoAdd) {
        $err = [JmCsvEditor.DataGenerator]::Validate($spec, $Count)
        if ($err) { Write-Line ('[ERROR] ' + $err) Red; return 3 }
        $pos = ($Position + '').Trim().ToLowerInvariant()
        $insertAt = $doc.Recs.Count
        if ($pos -eq '' -or $pos -eq 'end') { $insertAt = $doc.Recs.Count }
        elseif ($pos -eq 'start' -or $pos -eq 'top') { $insertAt = $doc.HeaderOffset }
        else {
            $rn = 0
            if ([int]::TryParse($pos, [ref]$rn) -and $rn -ge 1) {
                $insertAt = [Math]::Min($doc.Recs.Count, $doc.HeaderOffset + $rn - 1)
            } else {
                Write-Line ('[ERROR] -Position の指定が正しくありません（end / start / 1 始まりの行番号）: ' + $Position) Red
                return 3
            }
        }
        $fr = $doc.AutoAddRows($insertAt, $col, $spec, $Count, $null)
    } else {
        $um = ($UpdateMode + '').Trim().ToLowerInvariant()
        if ($um -notin @('all', 'blank', 'nonblank')) {
            Write-Line ('[ERROR] -UpdateMode の指定が正しくありません（all / blank / nonblank）: ' + $UpdateMode) Red
            return 3
        }
        if ($RowStart -lt 0 -or $RowEnd -lt 0) {
            Write-Line '[ERROR] -RowStart / -RowEnd には 1 以上の行番号を指定してください。' Red
            return 3
        }
        if ($RowStart -gt 0 -or $RowEnd -gt 0) { $recs = $doc.RangeDataRecs($RowStart, $RowEnd) } else { $recs = $doc.AllDataRecs() }
        $eligible = $doc.CountUpdateEligible($recs, $col, $um)
        $err = [JmCsvEditor.DataGenerator]::Validate($spec, [Math]::Max(1, $eligible))
        if ($err) { Write-Line ('[ERROR] ' + $err) Red; return 3 }
        $fr = $doc.UpdateColumnValues($recs, $col, $spec, $um, $null)
    }

    $target = $(if ($OutPath) { Resolve-UserPath $OutPath } else { $full })
    if ($OutPath) {
        $inProt = New-Object System.Collections.Generic.List[object]
        if ($rs.UsedJmx) { $inProt.Add(@{ Label = '参照 JMX'; Path = [string]$rs.UsedJmx }) }
        if ($ValuesFile -and ($spec.Pattern -eq 'list' -or $spec.Pattern -eq 'fixed')) {
            $vfProt = Resolve-UserPath $ValuesFile
            if ($vfProt) { $inProt.Add(@{ Label = '候補ファイル (-ValuesFile)'; Path = $vfProt }) }
        }
        $colErr = Find-OutputPathCollision $inProt @(@{ Label = '出力ファイル (-OutPath)'; Path = $target })
        if ($colErr) { Write-Line ('[ERROR] ' + $colErr) Red; return 3 }
    }
    $out = $doc.Build()
    $cr = [JmCsvEditor.Validator]::Run($doc, $out)
    $w = Write-FileSafely $target $out.Bytes -NoBackup:$NoBackup -NonInteractive
    if (-not $w.Ok) { Write-Line ('[ERROR] 保存できませんでした: ' + $w.Message) Red; return 3 }

    Write-Line ($script:ToolName + ' v' + $script:ToolVersion + ' - ' + $(if ($AutoAdd) { '行の自動追加' } else { '列の一括更新' }))
    Write-Line ('対象ファイル: ' + $target)
    Write-Line ('対象列      : ' + ($col + 1) + ' 列目（' + $colName + '）')
    Write-Line ('生成内容    : ' + [JmCsvEditor.DataGenerator]::Describe($spec))
    if ($AutoAdd) {
        Write-Line ('結果        : ' + $fr.Added.ToString('N0') + ' 行を追加しました（データ総数: ' + $doc.DataCount.ToString('N0') + ' 行）') Green
    } else {
        Write-Line ('結果        : ' + $fr.Updated.ToString('N0') + ' 行を更新・' + $fr.Skipped.ToString('N0') + ' 行をスキップ・' + $fr.Unchanged.ToString('N0') + ' 行は同値') Green
    }
    if ($w.Backup) { Write-Line ('バックアップ: ' + $w.Backup) }
    elseif ($w.BackupError) { Write-Line ('[WARN] バックアップを作成できませんでした: ' + $w.BackupError) Yellow }
    if ($cr.Errors -gt 0 -or $cr.Warnings -gt 0) {
        Write-Line ('[WARN] JMeter チェック: エラー ' + $cr.Errors + ' 件・警告 ' + $cr.Warnings + ' 件（-Check で詳細を確認できます）') Yellow
    } else {
        Write-Line 'JMeter チェック: 問題なし'
    }
    return 0
}
function Get-AnalyzeFileList([string]$targetPath, [bool]$recursive, [bool]$includeTsv) {
    $result = New-Object System.Collections.Generic.List[object]
    if ([string]::IsNullOrWhiteSpace($targetPath)) { return $result.ToArray() }
    if (Test-Path -LiteralPath $targetPath -PathType Leaf) {
        $fi = Get-Item -LiteralPath $targetPath
        $result.Add([pscustomobject]@{ FullName = $fi.FullName; RelPath = $fi.Name; Length = $fi.Length; LastWriteTime = $fi.LastWriteTime })
        return $result.ToArray()
    }
    if (-not (Test-Path -LiteralPath $targetPath -PathType Container)) { return $result.ToArray() }
    $baseFull = [IO.Path]::GetFullPath($targetPath).TrimEnd('\', '/')
    $exts = @('.csv')
    if ($includeTsv) { $exts += '.tsv' }
    $items = @()
    if ($recursive) {
        $items = @(Get-ChildItem -LiteralPath $baseFull -File -Recurse -ErrorAction SilentlyContinue)
    } else {
        $items = @(Get-ChildItem -LiteralPath $baseFull -File -ErrorAction SilentlyContinue)
    }
    $filtered = @($items | Where-Object { $exts -contains $_.Extension.ToLowerInvariant() } | Sort-Object { $_.FullName.ToLowerInvariant() })
    foreach ($fi in $filtered) {
        $rel = $fi.FullName
        if ($rel.StartsWith($baseFull + '\', [StringComparison]::OrdinalIgnoreCase)) { $rel = $rel.Substring($baseFull.Length + 1) }
        elseif ($rel.StartsWith($baseFull + '/', [StringComparison]::OrdinalIgnoreCase)) { $rel = $rel.Substring($baseFull.Length + 1) }
        $result.Add([pscustomobject]@{ FullName = $fi.FullName; RelPath = $rel; Length = $fi.Length; LastWriteTime = $fi.LastWriteTime })
    }
    return $result.ToArray()
}
function Find-JmxDataSetsCached([string]$csvFull, [hashtable]$jmxCache) {
    $res = New-Object System.Collections.Generic.List[object]
    $dirs = New-Object System.Collections.Generic.List[string]
    $d = [IO.Path]::GetDirectoryName($csvFull)
    for ($k = 0; $k -lt 3 -and $d; $k++) { $dirs.Add($d); $d = [IO.Path]::GetDirectoryName($d) }
    $count = 0
    foreach ($dir in $dirs) {
        $dirKey = 'DIR|' + $dir.ToLowerInvariant()
        $jmxFiles = $null
        if ($jmxCache.ContainsKey($dirKey)) {
            $jmxFiles = $jmxCache[$dirKey]
        } else {
            try { $jmxFiles = @(Get-ChildItem -LiteralPath $dir -Filter '*.jmx' -File -ErrorAction Stop | Where-Object { $_.Length -lt 64MB } | Sort-Object Name) }
            catch { $jmxFiles = @() }
            $jmxCache[$dirKey] = $jmxFiles
        }
        foreach ($f in $jmxFiles) {
            if ($count -ge 30) { break }
            $count++
            $fk = 'JMX|' + $f.FullName.ToLowerInvariant()
            $sets = $null
            if ($jmxCache.ContainsKey($fk)) {
                $sets = $jmxCache[$fk]
            } else {
                try { $sets = @(Read-JmxDataSets $f.FullName) } catch { $sets = @() }
                $jmxCache[$fk] = $sets
            }
            foreach ($s in $sets) {
                if ($s.Resolved -and [string]::Equals($s.Resolved, $csvFull, [StringComparison]::OrdinalIgnoreCase)) { $res.Add($s) }
            }
        }
    }
    return $res.ToArray()
}
function New-AnalyzeTargets([object[]]$fileItems, [bool]$useCliOverrides, [string]$explicitJmx = '', [string]$explicitDataSet = '', [System.Collections.Generic.List[string]]$usedJmxOut = $null) {
    $bp = $script:BoundParams
    $jmxCache = @{}
    $explicitAll = $null
    if ($explicitJmx) {
        $jf = Resolve-UserPath $explicitJmx
        if (-not (Test-Path -LiteralPath $jf -PathType Leaf)) { throw ('JMX が見つかりません: ' + $jf) }
        if ($null -ne $usedJmxOut -and -not $usedJmxOut.Contains($jf)) { $usedJmxOut.Add($jf) }
        $explicitAll = @(Read-JmxDataSets $jf)
    }
    $targets = New-Object 'System.Collections.Generic.List[JmCsvEditor.AnalyzeTarget]'
    foreach ($fi in $fileItems) {
        $full = [string]$fi.FullName
        $settings = New-DefaultSettings $full
        $source = '拡張子から推定'
        $sets = @()
        if ($null -ne $explicitAll) {
            if ($explicitDataSet) { $sets = @($explicitAll | Where-Object { $_.TestName -eq $explicitDataSet }) }
            else {
                $sets = @($explicitAll | Where-Object { $_.Resolved -and [string]::Equals($_.Resolved, $full, [StringComparison]::OrdinalIgnoreCase) })
                if ($sets.Count -eq 0 -and $explicitAll.Count -eq 1) { $sets = @($explicitAll[0]) }
            }
        } else {
            $sets = @(Find-JmxDataSetsCached $full $jmxCache)
            if ($explicitDataSet) { $sets = @($sets | Where-Object { $_.TestName -eq $explicitDataSet }) }
        }
        if ($sets.Count -gt 0) {
            $pick = @($sets | Where-Object { $_.Enabled })
            if ($pick.Count -eq 0) { $pick = $sets }
            $ds = $pick[0]
            if ($null -ne $usedJmxOut -and $ds.Jmx -and -not $usedJmxOut.Contains([string]$ds.Jmx)) { $usedJmxOut.Add([string]$ds.Jmx) }
            $settings = ConvertTo-ReadSettings $ds
            $source = 'JMX ' + (Get-LinkText $ds)
        }
        if ($useCliOverrides) {
            $over = @()
            if ($bp.ContainsKey('Delimiter')) { $settings.Delimiter = $Delimiter; $over += '区切り文字' }
            if ($bp.ContainsKey('Quoted')) { $settings.Quoted = ($Quoted -eq 'true'); $over += '引用符' }
            if ($bp.ContainsKey('VariableNames')) { $settings.VariableNames = $VariableNames; $over += '変数名' }
            if ($bp.ContainsKey('IgnoreFirstLine')) { $settings.IgnoreFirstLine = ($IgnoreFirstLine -eq 'true'); $over += '1 行目' }
            if ($bp.ContainsKey('FileEncoding')) { $settings.FileEncoding = $FileEncoding; $over += '文字コード' }
            if ($over.Count -gt 0) { $source += '・コマンドで指定: ' + ($over -join '・') }
        }
        $t = New-Object JmCsvEditor.AnalyzeTarget
        $t.FullPath = $full
        $t.RelPath = [string]$fi.RelPath
        $t.Settings = $settings
        $t.SettingSource = $source
        $t.FileSize = [long]$fi.Length
        $t.LastWriteTime = [datetime]$fi.LastWriteTime
        $targets.Add($t)
    }
    return , $targets
}
function Get-DefaultAnalyzeOutPath([string]$targetPath) {
    $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
    if ([string]::IsNullOrWhiteSpace($targetPath)) {
        return (Join-Path (Get-Location).ProviderPath ('csv_distribution_' + $stamp + '.xlsx'))
    }
    $full = [IO.Path]::GetFullPath($targetPath).TrimEnd('\', '/')
    if (Test-Path -LiteralPath $full -PathType Leaf) {
        $dir = [IO.Path]::GetDirectoryName($full)
        $base = [IO.Path]::GetFileNameWithoutExtension($full)
        return (Join-Path $dir ($base + '_distribution_' + $stamp + '.xlsx'))
    }
    $leaf = [IO.Path]::GetFileName($full)
    if ([string]::IsNullOrWhiteSpace($leaf)) { $leaf = 'csv' }
    return (Join-Path $full ('csv_distribution_' + $leaf + '_' + $stamp + '.xlsx'))
}
function Invoke-AnalyzeMode {
    $targetFull = Resolve-UserPath $Path
    if (-not $targetFull) {
        Write-Line '[ERROR] -Analyze の後に、分析対象のフォルダ（または CSV ファイル）を指定してください（例: -Analyze output\stb4\data）' Red
        return 3
    }
    if (-not (Test-Path -LiteralPath $targetFull)) {
        Write-Line ('[ERROR] 指定されたパスが見つかりません: ' + $targetFull) Red
        return 3
    }
    if ($TopN -lt 1 -or $TopN -gt 100) {
        Write-Line '[ERROR] -TopN は 1 ～ 100 の範囲で指定してください。' Red
        return 3
    }
    if ($MaxSheets -lt 0 -or $MaxSheets -gt 200) {
        Write-Line '[ERROR] -MaxSheets は 0 ～ 200 の範囲で指定してください。' Red
        return 3
    }
    $recursive = (-not [bool]$NoRecurse)
    $fileItems = @(Get-AnalyzeFileList $targetFull $recursive ([bool]$IncludeTsv))
    if ($fileItems.Count -eq 0) {
        $extLabel = $(if ($IncludeTsv) { 'CSV / TSV' } else { 'CSV' })
        Write-Line ('[ERROR] 指定されたフォルダ配下に分析対象の ' + $extLabel + ' ファイルが見つかりません: ' + $targetFull) Red
        return 3
    }
    $usedJmx = New-Object System.Collections.Generic.List[string]
    try {
        $targets = New-AnalyzeTargets $fileItems $true $Jmx $DataSet $usedJmx
    } catch {
        Write-Line ('[ERROR] ' + $_.Exception.Message) Red
        return 3
    }
    $outXlsx = $(if ($OutPath) { Resolve-UserPath $OutPath } else { Get-DefaultAnalyzeOutPath $targetFull })
    if ($OutPath -and (Test-Path -LiteralPath $outXlsx -PathType Container)) {
        Write-Line ('[ERROR] 出力先（出力 Excel (-OutPath)）に既存のフォルダは指定できません: ' + $outXlsx) Red
        return 3
    }
    if (-not $outXlsx.EndsWith('.xlsx', [StringComparison]::OrdinalIgnoreCase)) { $outXlsx += '.xlsx' }
    $jOut = $(if ($ReportJson) { Resolve-UserPath $ReportJson } else { $null })

    $inItems = New-Object System.Collections.Generic.List[object]
    foreach ($fi in $fileItems) {
        $inItems.Add(@{ Label = '分析対象ファイル'; Path = [string]$fi.FullName })
    }
    foreach ($jp in $usedJmx) {
        $inItems.Add(@{ Label = '参照 JMX'; Path = $jp })
    }
    $outItems = New-Object System.Collections.Generic.List[object]
    $outItems.Add(@{ Label = '出力 Excel (-OutPath)'; Path = $outXlsx })
    if ($jOut) { $outItems.Add(@{ Label = '出力 JSON (-ReportJson)'; Path = $jOut }) }
    $colErr = Find-OutputPathCollision $inItems $outItems
    if ($colErr) {
        Write-Line ('[ERROR] ' + $colErr) Red
        return 3
    }

    $opt = New-Object JmCsvEditor.AnalyzeOptions
    $opt.TargetDir = $targetFull
    $opt.Recursive = $recursive
    $opt.IncludeTsv = [bool]$IncludeTsv
    $opt.TopN = $TopN
    $opt.MaxDetailSheets = $MaxSheets
    $opt.OutPath = $outXlsx
    $opt.ToolVersion = $script:ToolVersion

    $job = New-Object JmCsvEditor.AnalyzeJob
    $job.Targets = $targets
    $job.Options = $opt
    $job.RunSync()
    if ($job.Error) {
        Write-Line ('[ERROR] 分析または Excel 出力に失敗しました: ' + $job.Error) Red
        return 3
    }
    $fd = $job.Result
    Write-Line ($script:ToolName + ' v' + $script:ToolVersion + ' - CSV データ分布分析')
    Write-Line ('対象パス    : ' + $targetFull + '（' + $(if ($recursive) { 'サブフォルダ含む' } else { '直下のみ' }) + '）')
    Write-Line ('対象ファイル: ' + $fd.TotalFiles.ToString('N0') + ' 件（読込成功 ' + $fd.ReadableFiles.ToString('N0') + ' / 失敗 ' + $fd.ErrorFiles.ToString('N0') + '）')
    Write-Line ('総データ行  : ' + $fd.TotalDataRows.ToString('N0') + ' 行 ／ 総列数: ' + $fd.TotalCols.ToString('N0') + ' 列（うち数値列 ' + $fd.NumericColCount.ToString('N0') + ' 列）')
    Write-Line ('全体空白率  : ' + ($fd.OverallEmptyRate * 100.0).ToString('0.00', [System.Globalization.CultureInfo]::InvariantCulture) + '% ／ 重複行ありファイル: ' + $fd.DupRowFileCount.ToString('N0') + ' 件')
    Write-Line ('検出事項    : 警告 ' + $fd.WarnAlertCount.ToString('N0') + ' 件・注意 ' + $fd.CautionAlertCount.ToString('N0') + ' 件（JMeter エラー ' + $fd.TotalJmErrors.ToString('N0') + ' / 警告 ' + $fd.TotalJmWarnings.ToString('N0') + '）')
    Write-Line ('出力 Excel  : ' + $outXlsx) Green

    if ($ReportJson) {
        $jFiles = New-Object System.Collections.Generic.List[object]
        foreach ($f in $fd.Files) {
            $jCols = New-Object System.Collections.Generic.List[object]
            foreach ($c in $f.Columns) {
                $jTop = New-Object System.Collections.Generic.List[object]
                foreach ($tv in $c.TopValues) {
                    $jTop.Add([ordered]@{ value = $tv.DisplayValue; count = $tv.Count; ratio = [Math]::Round($tv.Ratio, 6); cumRatio = [Math]::Round($tv.CumRatio, 6) })
                }
                $jCols.Add([ordered]@{
                        index = ($c.ColIndex + 1); name = $c.ColName; inferredType = $c.InferredType; distLabel = $c.DistLabel
                        totalRows = $c.TotalRows; nonEmpty = $c.NonEmptyCount; empty = $c.EmptyCount; missing = $c.MissingCount
                        emptyRate = [Math]::Round($c.EmptyRate, 6); distinct = $c.DistinctCount; uniqueRate = [Math]::Round($c.UniqueRate, 6)
                        mode = $c.ModeValue; modeCount = $c.ModeCount; top1Rate = [Math]::Round($c.Top1Rate, 6); top3Rate = [Math]::Round($c.Top3Rate, 6)
                        normEntropy = $(if ([double]::IsNaN($c.NormEntropy)) { $null } else { [Math]::Round($c.NormEntropy, 6) })
                        minLen = $c.MinLen; avgLen = [Math]::Round($c.AvgLen, 2); maxLen = $c.MaxLen
                        isNumeric = $c.IsNumeric
                        numMin = $(if ($c.IsNumeric -and -not [double]::IsNaN($c.NumMin)) { $c.NumMin } else { $null })
                        numMedian = $(if ($c.IsNumeric -and -not [double]::IsNaN($c.NumMedian)) { $c.NumMedian } else { $null })
                        numMean = $(if ($c.IsNumeric -and -not [double]::IsNaN($c.NumMean)) { [Math]::Round($c.NumMean, 6) } else { $null })
                        numMax = $(if ($c.IsNumeric -and -not [double]::IsNaN($c.NumMax)) { $c.NumMax } else { $null })
                        topValues = $jTop; notes = @($c.Notes)
                    })
            }
            $jFiles.Add([ordered]@{
                    relPath = $f.RelPath; sheetName = $f.SheetName; size = $f.FileSize; encoding = $f.EncKey; newline = $f.Newline
                    dataRows = $f.DataRows; colCount = $f.ColCount; emptyRate = [Math]::Round($f.EmptyRate, 6)
                    dupRows = $f.DupRowCount; dupRowRate = [Math]::Round($f.DupRowRate, 6)
                    jmErrors = $f.JmErrors; jmWarnings = $f.JmWarnings; judgment = $f.Judgment; loadError = $f.LoadError
                    columns = $jCols
                })
        }
        $rep = [ordered]@{
            tool = $script:ToolVersion; targetDir = $targetFull; outExcel = $outXlsx
            totalFiles = $fd.TotalFiles; readableFiles = $fd.ReadableFiles; errorFiles = $fd.ErrorFiles
            totalDataRows = $fd.TotalDataRows; totalCols = $fd.TotalCols; numericCols = $fd.NumericColCount
            overallEmptyRate = [Math]::Round($fd.OverallEmptyRate, 6); warnAlerts = $fd.WarnAlertCount; cautionAlerts = $fd.CautionAlertCount
            files = $jFiles
        }
        try {
            Write-Utf8TextAtomic $jOut ($rep | ConvertTo-Json -Depth 8)
        } catch {
            Write-Line ('[ERROR] JSON レポートに書き込めません（Excel は出力済み: ' + $outXlsx + '）: ' + $jOut + '（' + $_.Exception.Message + '）') Red
            return 3
        }
    }
    return 0
}

# ----------------------------------------------------------------------------- 画面: 設定の保存（%APPDATA%\JMeterCsvEditor\settings.json）
function Get-ConfDir { return (Join-Path $env:APPDATA 'JMeterCsvEditor') }
function Read-Conf {
    $c = [ordered]@{ Recent = @(); Backup = $true; BackupKeep = 20; WordWrap = $true; Window = $null; Split = 0; DetailSplit = 0; Links = @(); Analyze = $null }
    try {
        $p = Join-Path (Get-ConfDir) 'settings.json'
        if (Test-Path -LiteralPath $p) {
            $j = [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8) | ConvertFrom-Json
            foreach ($k in @('Backup', 'BackupKeep', 'WordWrap', 'Split', 'DetailSplit')) { if ($null -ne $j.$k) { $c[$k] = $j.$k } }
            if ($j.Recent) { $c.Recent = @($j.Recent | ForEach-Object { [string]$_ }) }
            if ($j.Window) { $c.Window = $j.Window }
            if ($j.Links) { $c.Links = @($j.Links) }
            if ($j.Analyze) { $c.Analyze = $j.Analyze }
        }
    } catch { }
    return $c
}
function Save-Conf {
    try {
        $App = $script:App
        $c = $App.Conf
        $f = $App.Form
        if ($f) {
            $b = $f.RestoreBounds
            if ($f.WindowState -eq 'Normal') { $b = $f.Bounds }
            $c.Window = [ordered]@{ X = $b.X; Y = $b.Y; W = $b.Width; H = $b.Height; Max = ($f.WindowState -eq 'Maximized') }
            $c.Split = $App.Ctl.Split.SplitterDistance
            $c.DetailSplit = $App.Ctl.DetailSplit.SplitterDistance
        }
        $dir = Get-ConfDir
        if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir) }
        $json = [pscustomobject]$c | ConvertTo-Json -Depth 5
        [IO.File]::WriteAllText((Join-Path $dir 'settings.json'), $json, (New-Object Text.UTF8Encoding($false)))
    } catch { }
}
function Add-Recent([string]$p) {
    $c = $script:App.Conf
    $list = @($p) + @($c.Recent | Where-Object { $_ -and -not [string]::Equals($_, $p, [StringComparison]::OrdinalIgnoreCase) })
    $c.Recent = @($list | Select-Object -First 12)
}
function Set-Link([string]$file, $ds) {
    $c = $script:App.Conf
    $rest = @($c.Links | Where-Object { $_ -and -not [string]::Equals([string]$_.File, $file, [StringComparison]::OrdinalIgnoreCase) })
    if ($ds) { $rest = @([pscustomobject]@{ File = $file; Jmx = $ds.Jmx; Index = $ds.Index; TestName = $ds.TestName }) + $rest }
    else { $rest = @([pscustomobject]@{ File = $file; Jmx = ''; Index = -1; TestName = '' }) + $rest }
    $c.Links = @($rest | Select-Object -First 200)
}
function Get-Link([string]$file) {
    foreach ($l in $script:App.Conf.Links) { if ($l -and [string]::Equals([string]$l.File, $file, [StringComparison]::OrdinalIgnoreCase)) { return $l } }
    return $null
}

# ----------------------------------------------------------------------------- 画面: 部品
function S([double]$v) { return [int][Math]::Round($v * $script:App.Scale) }
function Get-UiFontName {
    foreach ($n in @('Meiryo UI', 'Yu Gothic UI', 'Segoe UI')) {
        $f = New-Object System.Drawing.Font($n, 9)
        $ok = $f.Name -eq $n
        $f.Dispose()
        if ($ok) { return $n }
    }
    return 'Microsoft Sans Serif'
}
function New-Glyph([int]$code, $color, [int]$size) {
    return [JmCsvEditor.Icons]::Glyph([string][char]$code, $color, $size)
}
function New-Label([string]$text, [string]$style = '') {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $text
    $l.AutoSize = $true
    $l.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 7), (S 3), (S 3))
    $l.ForeColor = [JmCsvEditor.Theme]::Text
    switch ($style) {
        'bold' { $l.Font = $script:App.FontBold }
        'title' { $l.Font = $script:App.FontBold; $l.ForeColor = [JmCsvEditor.Theme]::Accent }
        'muted' { $l.ForeColor = [JmCsvEditor.Theme]::Muted }
        'warn' { $l.ForeColor = [JmCsvEditor.Theme]::Warn }
        'warnbold' { $l.ForeColor = [JmCsvEditor.Theme]::Warn; $l.Font = $script:App.FontBold }
        'accent' { $l.ForeColor = [JmCsvEditor.Theme]::Accent }
    }
    return $l
}
function New-Button([string]$text, [switch]$Primary, [int]$Glyph = 0) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $text
    $b.AutoSize = $true
    $b.AutoSizeMode = 'GrowAndShrink'
    $b.FlatStyle = 'Flat'
    $b.Padding = New-Object System.Windows.Forms.Padding((S 10), (S 3), (S 10), (S 3))
    $b.Margin = New-Object System.Windows.Forms.Padding((S 4), (S 3), (S 4), (S 3))
    $b.Cursor = [System.Windows.Forms.Cursors]::Hand
    $b.UseVisualStyleBackColor = $false
    if ($Primary) {
        Set-PrimaryLook $b
        $b.FlatAppearance.MouseOverBackColor = [System.Drawing.Color]::FromArgb(0x2A, 0x3F, 0x66)
        $b.FlatAppearance.MouseDownBackColor = [System.Drawing.Color]::FromArgb(0x12, 0x1E, 0x36)
        $b.Add_EnabledChanged({ Set-PrimaryLook $this })
    } else {
        $b.BackColor = [JmCsvEditor.Theme]::Back
        $b.ForeColor = [JmCsvEditor.Theme]::Text
        $b.FlatAppearance.BorderColor = [JmCsvEditor.Theme]::Border
        $b.FlatAppearance.MouseOverBackColor = [JmCsvEditor.Theme]::AccentSoft
        $b.FlatAppearance.MouseDownBackColor = [JmCsvEditor.Theme]::Panel2
    }
    if ($Glyph) {
        $color = [JmCsvEditor.Theme]::Accent
        if ($Primary) { $color = [System.Drawing.Color]::White }
        $b.Image = New-Glyph $Glyph $color (S 16)
        $b.TextImageRelation = 'ImageBeforeText'
        $b.ImageAlign = 'MiddleLeft'
    }
    return $b
}
function Set-PrimaryLook($b) {
    # 主ボタン: 使えるときはネイビー、使えないときは薄いグレー
    if ($b.Enabled) {
        $b.BackColor = [JmCsvEditor.Theme]::Accent
        $b.ForeColor = [System.Drawing.Color]::White
        $b.FlatAppearance.BorderColor = [JmCsvEditor.Theme]::Accent
    } else {
        $b.BackColor = [JmCsvEditor.Theme]::Panel2
        $b.ForeColor = [JmCsvEditor.Theme]::Muted
        $b.FlatAppearance.BorderColor = [JmCsvEditor.Theme]::Border
    }
}
function New-Flow([string]$dir = 'LeftToRight') {
    $f = New-Object System.Windows.Forms.FlowLayoutPanel
    $f.FlowDirection = $dir
    $f.AutoSize = $true
    $f.AutoSizeMode = 'GrowAndShrink'
    $f.WrapContents = $true
    $f.Margin = New-Object System.Windows.Forms.Padding(0)
    $f.Padding = New-Object System.Windows.Forms.Padding(0)
    return $f
}
function New-Dialog([string]$title, [int]$w, [int]$h, [switch]$Sizable) {
    $f = New-Object System.Windows.Forms.Form
    $f.Text = $title
    $f.Font = $script:App.Font
    $f.BackColor = [JmCsvEditor.Theme]::Back
    $f.ForeColor = [JmCsvEditor.Theme]::Text
    $f.StartPosition = 'CenterParent'
    $f.ShowInTaskbar = $false
    $f.MinimizeBox = $false
    $f.AutoScaleMode = 'None'
    if ($script:App.Icon) { $f.Icon = $script:App.Icon }
    if ($Sizable) { $f.FormBorderStyle = 'Sizable'; $f.MaximizeBox = $true; $f.ClientSize = New-Object System.Drawing.Size($w, $h); $f.MinimumSize = New-Object System.Drawing.Size([int]($w * 0.6), [int]($h * 0.6)) }
    else { $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; if ($w -gt 0) { $f.ClientSize = New-Object System.Drawing.Size($w, $h) } }
    return $f
}
function Get-Owner { if ($script:App.Form -and $script:App.Form.Visible) { return $script:App.Form } return $null }

# 色・フォントを揃えたメッセージ（戻り値: OK / Yes / No / Cancel）
function Show-Msg([string]$text, [string]$buttons = 'OK', [string]$kind = 'info', [string]$title = '') {
    if (-not $title) { $title = $script:ToolName }
    $f = New-Dialog $title 0 0
    $f.AutoSize = $true
    $f.AutoSizeMode = 'GrowAndShrink'
    $f.Padding = New-Object System.Windows.Forms.Padding((S 18), (S 16), (S 18), (S 12))
    $tl = New-Object System.Windows.Forms.TableLayoutPanel
    $tl.AutoSize = $true
    $tl.ColumnCount = 2
    $tl.RowCount = 2
    [void]$tl.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    [void]$tl.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    $glyph = 0xE946; $color = [JmCsvEditor.Theme]::Accent
    switch ($kind) { 'warn' { $glyph = 0xE7BA; $color = [JmCsvEditor.Theme]::Warn } 'error' { $glyph = 0xEA39; $color = [JmCsvEditor.Theme]::Warn } 'question' { $glyph = 0xE9CE } }
    $pb = New-Object System.Windows.Forms.PictureBox
    $pb.Image = New-Glyph $glyph $color (S 34)
    $pb.SizeMode = 'AutoSize'
    $pb.Margin = New-Object System.Windows.Forms.Padding(0, 0, (S 14), 0)
    $tl.Controls.Add($pb, 0, 0)
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.AutoSize = $true
    $lbl.MaximumSize = New-Object System.Drawing.Size((S 560), 0)
    $lbl.Text = $text
    $lbl.Margin = New-Object System.Windows.Forms.Padding(0, (S 6), 0, (S 14))
    if ($kind -eq 'warn' -or $kind -eq 'error') { $lbl.ForeColor = [JmCsvEditor.Theme]::Warn }
    $tl.Controls.Add($lbl, 1, 0)
    $fl = New-Flow 'RightToLeft'
    $fl.Anchor = 'Right'
    $fl.WrapContents = $false
    $tl.Controls.Add($fl, 0, 1)
    $tl.SetColumnSpan($fl, 2)
    # （switch の結果に代入すると 1 組だけの配列が展開されるため、if で代入する）
    if ($buttons -eq 'YesNoCancel') { $defs = @(@('はい', 'Yes'), @('いいえ', 'No'), @('キャンセル', 'Cancel')) }
    elseif ($buttons -eq 'YesNo') { $defs = @(@('はい', 'Yes'), @('いいえ', 'No')) }
    elseif ($buttons -eq 'OKCancel') { $defs = @(@('OK', 'OK'), @('キャンセル', 'Cancel')) }
    else { $defs = @(, @('OK', 'OK')) }
    $btns = @()
    for ($k = $defs.Count - 1; $k -ge 0; $k--) {
        $b = New-Button $defs[$k][0] -Primary:($k -eq 0)
        $b.Tag = $defs[$k][1]
        $b.MinimumSize = New-Object System.Drawing.Size((S 92), 0)
        $b.Add_Click({ $frm = $this.FindForm(); $frm.Tag = $this.Tag; $frm.Close() })
        $fl.Controls.Add($b)
        $btns = @($b) + $btns
    }
    $f.Controls.Add($tl)
    $f.AcceptButton = $btns[0]
    $f.CancelButton = $btns[$btns.Count - 1]
    $f.Add_Shown({ $this.AcceptButton.Focus() })
    [void]$f.ShowDialog((Get-Owner))
    $r = [string]$f.Tag
    if (-not $r) { $r = [string]$btns[$btns.Count - 1].Tag }
    $f.Dispose()
    return $r
}
function Show-ErrorBox($ex) {
    $msg = $ex.Message
    if ($ex.InnerException) { $msg = $ex.InnerException.Message }
    try { Write-ErrorLog $ex } catch { }
    try { [void](Show-Msg ("予期しないエラーが発生しました。`r`n`r`n" + $msg + "`r`n`r`n（詳細: " + (Join-Path (Get-ConfDir) 'error.log') + '）') 'OK' 'error') }
    catch { [System.Windows.Forms.MessageBox]::Show($msg, $script:ToolName) | Out-Null }
}
function Write-ErrorLog($ex) {
    $dir = Get-ConfDir
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir) }
    $t = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') + ' v' + $script:ToolVersion + "`r`n" + ($ex | Out-String) + "`r`n" + $ex.ToString() + "`r`n`r`n"
    [IO.File]::AppendAllText((Join-Path $dir 'error.log'), $t, (New-Object Text.UTF8Encoding($false)))
}
function Show-InputBox([string]$title, [string]$prompt, [string]$value = '', [string]$note = '') {
    $f = New-Dialog $title (S 520) 0
    $f.AutoSize = $true
    $f.AutoSizeMode = 'GrowAndShrink'
    $f.Padding = New-Object System.Windows.Forms.Padding((S 16))
    $fl = New-Flow 'TopDown'
    $fl.WrapContents = $false
    $fl.Controls.Add((New-Label $prompt 'bold'))
    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Width = S 480
    $tb.Text = $value
    $tb.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 4), (S 3), (S 4))
    $fl.Controls.Add($tb)
    if ($note) { $n = New-Label $note 'muted'; $n.MaximumSize = New-Object System.Drawing.Size((S 480), 0); $fl.Controls.Add($n) }
    $bl = New-Flow 'RightToLeft'
    $bl.Width = S 486
    $bl.AutoSize = $false
    $bl.Height = S 40
    $cancel = New-Button 'キャンセル'
    $cancel.DialogResult = 'Cancel'
    $ok = New-Button 'OK' -Primary
    $ok.DialogResult = 'OK'
    $ok.MinimumSize = New-Object System.Drawing.Size((S 92), 0)
    $cancel.MinimumSize = New-Object System.Drawing.Size((S 92), 0)
    $bl.Controls.Add($cancel); $bl.Controls.Add($ok)
    $fl.Controls.Add($bl)
    $f.Controls.Add($fl)
    $f.AcceptButton = $ok
    $f.CancelButton = $cancel
    $f.Add_Shown({ $this.Controls[0].Controls[1].SelectAll(); $this.Controls[0].Controls[1].Focus() })
    $r = $f.ShowDialog((Get-Owner))
    $v = $tb.Text
    $f.Dispose()
    if ($r -ne 'OK') { return $null }
    return $v
}

# ----------------------------------------------------------------------------- 画面: 読み込み・バックグラウンド処理
function Wait-BackgroundJob($job, [string]$caption) {
    $App = $script:App
    $job.Start()
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while (-not $job.Done -and $sw.ElapsedMilliseconds -lt 350) { Start-Sleep -Milliseconds 10 }
    $App.JobCancelled = $false
    if (-not $job.Done) {
        $f = New-Dialog $caption (S 520) (S 132)
        $f.ControlBox = $false
        $lbl = New-Label ($caption + ' …') 'bold'
        $lbl.AutoSize = $false
        $lbl.AutoEllipsis = $true
        $lbl.Location = New-Object System.Drawing.Point((S 18), (S 14))
        $lbl.Size = New-Object System.Drawing.Size((S 484), (S 24))
        $bar = New-Object System.Windows.Forms.ProgressBar
        $bar.Location = New-Object System.Drawing.Point((S 20), (S 46))
        $bar.Size = New-Object System.Drawing.Size((S 480), (S 18))
        $bar.Maximum = 100
        $cancel = New-Button 'キャンセル'
        $cancel.Location = New-Object System.Drawing.Point((S 400), (S 80))
        $cancel.Add_Click({
                $script:App.JobCancelled = $true
                if ($script:App.ProgJob) { $script:App.ProgJob.Cancel = $true }
                $this.FindForm().Close()
            })
        $f.Controls.AddRange(@($lbl, $bar, $cancel))
        $App.ProgJob = $job
        $App.ProgBar = $bar
        $App.ProgLbl = $lbl
        $App.ProgForm = $f
        $timer = New-Object System.Windows.Forms.Timer
        $timer.Interval = 60
        $timer.Add_Tick({
                $a = $script:App
                if ($a.ProgBar) { $a.ProgBar.Value = [Math]::Min(100, [Math]::Max(0, $a.ProgJob.Percent)) }
                if ($a.ProgLbl -and ($a.ProgJob.PSObject.Properties.Match('Status').Count -gt 0)) {
                    $st = [string]$a.ProgJob.Status
                    if ($st) { $a.ProgLbl.Text = $st }
                }
                if ($a.ProgJob.Done -and $a.ProgForm.Visible) { $a.ProgForm.Close() }
            })
        $timer.Start()
        [void]$f.ShowDialog((Get-Owner))
        $timer.Stop(); $timer.Dispose()
        $App.ProgBar = $null
        $App.ProgLbl = $null
        $App.ProgJob = $null
        $f.Dispose()
    }
    return @{ Cancelled = [bool]$App.JobCancelled; ElapsedMs = $sw.ElapsedMilliseconds }
}
function Invoke-LoadJob($job, [string]$caption) {
    $App = $script:App
    $w = Wait-BackgroundJob $job $caption
    if ($w.Cancelled) { Set-Message '読み込みを中止しました'; return $null }
    if ($job.Error) { [void](Show-Msg ('ファイルを読み込めません。' + "`r`n`r`n" + $job.Error) 'OK' 'error'); return $null }
    $App.LastLoadMs = $w.ElapsedMs
    return $job.Result
}
function Invoke-CheckJob($doc, [bool]$buildBytes, [string]$caption) {
    $job = New-Object JmCsvEditor.CheckJob
    $job.Doc = $doc
    $job.BuildBytes = $buildBytes
    $w = Wait-BackgroundJob $job $caption
    if ($w.Cancelled) { return $null }
    if ($job.Error) { [void](Show-Msg ('確認処理でエラーが発生しました。' + "`r`n`r`n" + $job.Error) 'OK' 'error'); return $null }
    if ($null -eq $job.Result) { return $null }
    return @{ Out = $job.Out; Cr = $job.Result }
}
function Resolve-ReadSettings([string]$full, [switch]$Ask) {
    # 読み込みの設定: 前回選んだ CSV Data Set → JMX から自動で探す → 拡張子から推定
    $res = @{ Settings = (New-DefaultSettings $full); Link = $null; Note = 'JMX 未連携（拡張子から推定）' }
    $sets = @()
    try { $sets = @(Find-JmxDataSets $full) } catch { $sets = @() }
    $remembered = Get-Link $full
    if ($remembered -and $remembered.Jmx -and (Test-Path -LiteralPath $remembered.Jmx)) {
        try {
            $all = @(Read-JmxDataSets $remembered.Jmx)
            $hit = @($all | Where-Object { $_.Index -eq $remembered.Index -and $_.TestName -eq $remembered.TestName })
            if ($hit.Count -gt 0) { $res.Settings = ConvertTo-ReadSettings $hit[0]; $res.Link = $hit[0]; $res.Note = ''; return $res }
        } catch { }
    } elseif ($remembered -and -not $remembered.Jmx -and $sets.Count -eq 0) { return $res }
    if ($sets.Count -eq 0) { return $res }
    $keys = @($sets | ForEach-Object { Get-SettingsKey $_ } | Select-Object -Unique)
    $pick = $null
    if ($keys.Count -eq 1) {
        $en = @($sets | Where-Object { $_.Enabled })
        if ($en.Count -gt 0) { $pick = $en[0] } else { $pick = $sets[0] }
    } else {
        $pick = Show-JmxPicker $sets $full
        if ($null -eq $pick) { return $res }
        if ($pick -is [string]) { return $res }
    }
    $res.Settings = ConvertTo-ReadSettings $pick
    $res.Link = $pick
    $res.Note = ''
    if (@($sets).Count -gt 1) { $res.Note = '同じファイルを読む CSV Data Set: ' + @($sets).Count + ' 件' }
    return $res
}
function Open-CsvFile([string]$path, [switch]$NoConfirm, $settingsInfo = $null) {
    $App = $script:App
    if (-not $NoConfirm -and -not (Confirm-Discard)) { return }
    $full = $null
    try { $full = [IO.Path]::GetFullPath($path) } catch { }
    if (-not $full -or -not (Test-Path -LiteralPath $full -PathType Leaf)) { [void](Show-Msg ('ファイルが見つかりません。' + "`r`n" + $path) 'OK' 'warn'); return }
    Set-Message '読み込みの設定を確認しています…'
    $App.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        if ($null -eq $settingsInfo) { $settingsInfo = Resolve-ReadSettings $full }
    } finally { $App.Form.Cursor = [System.Windows.Forms.Cursors]::Default }
    $job = New-Object JmCsvEditor.LoadJob
    $job.Path = $full
    $job.S = $settingsInfo.Settings
    $doc = Invoke-LoadJob $job '読み込み中'
    if ($null -eq $doc) { Set-Message ''; return }
    $App.FileStamp = @{ Size = $job.FileSize; Time = $job.FileTime }
    $App.IgnoredStamp = ''
    $App.Link = $settingsInfo.Link
    $App.LinkNote = $settingsInfo.Note
    $App.LinkSettings = $settingsInfo.Settings.Clone()
    Set-Document $doc
    Add-Recent $full
    if ($settingsInfo.Link) { Set-Link $full $settingsInfo.Link }
    $msg = '読み込みました（' + $doc.DataCount.ToString('N0') + ' 行・' + $App.LastLoadMs.ToString('N0') + ' ms）'
    if (-not (Test-Writable $full)) {
        $msg += '。このファイルはほかのアプリ（Excel など）で開かれているか、書き込みできません。保存するには閉じてください'
        [void](Show-Msg ('このファイルは、ほかのアプリ（Excel など）で開かれているか、読み取り専用のため、このままでは保存できません。' + "`r`n" + '編集する場合は、ほかのアプリでファイルを閉じてから保存してください。') 'OK' 'warn')
    }
    if ($doc.DecodeWarning) { [void](Show-Msg ($doc.DecodeWarning + '。') 'OK' 'warn') }
    Set-Message $msg
}
function Test-Writable([string]$p) {
    try {
        $fs = New-Object IO.FileStream($p, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::ReadWrite)
        $fs.Dispose()
        return $true
    } catch { return $false }
}
function Set-Document($doc) {
    $App = $script:App
    if ($App.CheckDlg -and -not $App.CheckDlg.IsDisposed) { $App.CheckDlg.Close() }
    $App.Doc = $doc
    $doc.ReadOnly = $App.ReadOnly
    $App.EdRec = -1; $App.EdCol = -1; $App.EdDirty = $false
    $App.DetailRec = -1
    $App.LastAddedRange = $null
    $App.Syncing = $true
    try {
        if ($App.FilterTimer) { $App.FilterTimer.Stop() }
        $App.Ctl.FilterText.Text = ''
        if ($App.FilterTimer) { $App.FilterTimer.Stop() }
        $App.Ctl.FilterChanged.Checked = $false
        $App.Ctl.FilterProblems.Checked = $false
        $App.Ctl.FilterClear.Enabled = $false
        $App.Ctl.FieldFilter.Text = ''
        $App.Fields.SetFilter('')
        # CsvGrid の OnDocChanged を先に登録してから PowerShell 側ハンドラを登録する（行数・列数の更新後に詳細欄を同期するため）
        $App.Grid.Attach($doc)
        $doc.add_Changed({ param($s, $e) On-DocChanged $s $e })
        $App.Fields.Bind($doc, -1)
        Update-ColumnLists
        Update-SettingsBar
        Update-Title
        if ($App.Grid.RowCount -gt 0) { [void]$App.Grid.GoTo($doc.HeaderOffset, 0) }
    } finally { $App.Syncing = $false }
    Sync-DetailFromGrid -Force
    Invoke-Check -Quiet
    Update-Status
}

# ----------------------------------------------------------------------------- 画面: 保存
function Confirm-Discard {
    $App = $script:App
    $d = $App.Doc
    if ($null -eq $d) { return $true }
    Complete-Edits
    if (-not (Test-DocDirty)) { return $true }
    $name = '新しいファイル'
    if ($d.Path) { $name = [IO.Path]::GetFileName($d.Path) }
    $r = Show-Msg ($name + ' は変更されています。保存しますか？') 'YesNoCancel' 'question'
    if ($r -eq 'Yes') { return (Save-Document) }
    return ($r -eq 'No')
}
function Test-DocDirty {
    $d = $script:App.Doc
    if ($null -eq $d) { return $false }
    return ($d.Dirty -or ($d.SaveEncKey -and $d.SaveEncKey -ne $d.EncKey) -or $d.NewlineMode -ne 'keep')
}
function Complete-Edits {
    $App = $script:App
    if ($App.Grid -and $App.Grid.IsCurrentCellInEditMode) { [void]$App.Grid.EndEdit() }
    if ($App.Fields -and $App.Fields.IsCurrentCellInEditMode) { [void]$App.Fields.EndEdit() }
    Save-Editor
}
function Save-Document([switch]$As) {
    $App = $script:App
    $d = $App.Doc
    if ($null -eq $d) { return $false }
    if ($d.ReadOnly -and -not $As) {
        Set-Message '読み取り専用のため上書き保存できません（［名前を付けて保存］を使ってください）'
        return $false
    }
    Complete-Edits
    $target = $d.Path
    if ($As -or -not $target) {
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Title = '名前を付けて保存'
        $dlg.Filter = 'CSV / TSV ファイル (*.csv;*.tsv;*.txt)|*.csv;*.tsv;*.txt|すべてのファイル (*.*)|*.*'
        if ($d.Path) { $dlg.InitialDirectory = [IO.Path]::GetDirectoryName($d.Path); $dlg.FileName = [IO.Path]::GetFileName($d.Path) }
        else { $dlg.FileName = $(if ($d.S.Quoted) { 'testdata.csv' } else { 'testdata.tsv' }) }
        $dlg.OverwritePrompt = $true
        if ($dlg.ShowDialog((Get-Owner)) -ne 'OK') { $dlg.Dispose(); return $false }
        $target = $dlg.FileName
        $dlg.Dispose()
    }
    if ($d.ReadOnly -and $d.Path -and [string]::Equals($target, $d.Path, [StringComparison]::OrdinalIgnoreCase)) {
        [void](Show-Msg '読み取り専用で開いているファイルには上書き保存できません。別のファイル名を指定してください。' 'OK' 'warn')
        Set-Message '保存を中止しました'
        return $false
    }
    # 保存前の確認（問題があれば修正案を提示。修正案を適用したら、もう一度確認する）
    $out = $null
    $approved = $false
    for ($round = 0; $round -lt 6; $round++) {
        $App.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        try {
            $chk = Invoke-CheckJob $d $true '保存前の JMeter 読み込みチェック'
        } finally { $App.Form.Cursor = [System.Windows.Forms.Cursors]::Default }
        if ($null -eq $chk) { Set-Message '保存を中止しました'; return $false }
        $out = $chk.Out
        $cr = $chk.Cr
        Set-CheckResult $cr
        if (($cr.Errors + $cr.Warnings) -eq 0) { $approved = $true; break }
        $res = Show-CheckDialog $cr 'save'
        if ($res.Action -eq 'fix') { Invoke-Fixes $res.Codes $cr; continue }
        if ($res.Action -eq 'save') { $approved = $true; break }
        if ($res.Action -eq 'jump') { Show-Location $res.Rec $res.Col; Set-Message '保存を中止しました。該当箇所を表示しています'; return $false }
        Set-Message '保存を中止しました'
        return $false
    }
    if (-not $approved) {
        $App.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        try {
            $chk = Invoke-CheckJob $d $true '保存前の JMeter 読み込みチェック'
        } finally { $App.Form.Cursor = [System.Windows.Forms.Cursors]::Default }
        if ($null -eq $chk) { Set-Message '保存を中止しました'; return $false }
        $out = $chk.Out
        $cr = $chk.Cr
        Set-CheckResult $cr
        if (($cr.Errors + $cr.Warnings) -gt 0) {
            Set-Message '自動修正を繰り返しても問題が残ったため保存を中止しました。内容を確認してください'
            return $false
        }
    }
    # 読み込んだ後に、ほかのアプリでファイルが変更されていないか
    if ($d.Path -and [string]::Equals($target, $d.Path, [StringComparison]::OrdinalIgnoreCase) -and (Test-Path -LiteralPath $target -PathType Leaf) -and $App.FileStamp) {
        $fi = Get-Item -LiteralPath $target
        if ($fi.Length -ne $App.FileStamp.Size -or $fi.LastWriteTimeUtc -ne $App.FileStamp.Time) {
            $r = Show-Msg ('読み込んだ後に、ほかのアプリでファイルが変更されています。' + "`r`n" + '上書きすると、その変更は失われます（上書き前の内容はバックアップに残ります）。上書きしますか？') 'YesNo' 'warn'
            if ($r -ne 'Yes') { Set-Message '保存を中止しました'; return $false }
        }
    }
    $w = Write-FileSafely $target $out.Bytes
    if (-not $w.Ok) { [void](Show-Msg $w.Message 'OK' 'error'); Set-Message '保存できませんでした'; return $false }
    $d.AfterSave($out, $target)
    $fi = Get-Item -LiteralPath $target
    $App.FileStamp = @{ Size = $fi.Length; Time = $fi.LastWriteTimeUtc }
    $App.IgnoredStamp = ''
    Add-Recent $target
    if ($App.Link) { Set-Link $target $App.Link }
    Update-Title
    Update-SettingsBar
    Update-Status
    $msg = '保存しました（' + [IO.Path]::GetFileName($target) + '・' + [JmCsvEditor.Codec]::EncLabel($out.EncKey) + '）'
    if ($w.Backup) { $msg += '。バックアップ: ' + $w.Backup }
    elseif ($w.BackupError) { $msg += '。バックアップを作成できませんでした: ' + $w.BackupError }
    Set-Message $msg
    return $true
}
function Get-BackupDir([string]$target) {
    $sha = [Security.Cryptography.SHA1]::Create()
    $h = $sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($target.ToLowerInvariant()))
    $sha.Dispose()
    $hex = -join ($h[0..3] | ForEach-Object { $_.ToString('x2') })
    return (Join-Path (Join-Path $env:LOCALAPPDATA 'JMeterCsvEditor\backup') ([IO.Path]::GetFileName($target) + '_' + $hex))
}
function Write-FileSafely([string]$target, [byte[]]$bytes, [switch]$NoBackup, [switch]$NonInteractive) {
    # 一時ファイルに書いてから置き換える（途中で失敗しても元のファイルは壊れない）。置き換える前の内容はバックアップに残す
    $App = $script:App
    $dir = [IO.Path]::GetDirectoryName($target)
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $tmp = Join-Path $dir ('.' + [IO.Path]::GetFileName($target) + '.' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.tmp')
    $res = @{ Ok = $false; Backup = $null; BackupError = $null; Message = '' }
    $doBackup = (-not $NoBackup)
    $keep = 20
    if ($App -and $App.Conf) {
        if ($doBackup) { $doBackup = [bool]$App.Conf.Backup }
        $keep = [Math]::Max(1, [int]$App.Conf.BackupKeep)
    }
    try {
        $fs = New-Object IO.FileStream($tmp, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
        try { $fs.Write($bytes, 0, $bytes.Length); $fs.Flush($true) } finally { $fs.Dispose() }
        if (Test-Path -LiteralPath $target -PathType Leaf) {
            if ($doBackup) {
                try {
                    $bd = Get-BackupDir $target
                    if (-not (Test-Path -LiteralPath $bd)) { [void](New-Item -ItemType Directory -Path $bd -Force) }
                    $bp = Join-Path $bd ((Get-Date).ToString('yyyyMMdd_HHmmss_fff') + '_' + [IO.Path]::GetFileName($target))
                    [IO.File]::Copy($target, $bp, $true)
                    $res.Backup = $bp
                    Get-ChildItem -LiteralPath $bd -File | Sort-Object Name -Descending | Select-Object -Skip $keep | Remove-Item -Force -ErrorAction SilentlyContinue
                } catch { $res.BackupError = $_.Exception.Message }
                if ($res.BackupError -and -not $NonInteractive) {
                    $r = Show-Msg ('保存前のバックアップを作成できませんでした。' + "`r`n" + $res.BackupError + "`r`n`r`n" + 'バックアップなしで保存しますか？') 'YesNo' 'warn'
                    if ($r -ne 'Yes') { throw (New-Object System.OperationCanceledException('保存を中止しました')) }
                }
            }
            [JmCsvEditor.SafeFile]::Replace($tmp, $target)
        } else {
            [IO.File]::Move($tmp, $target)
        }
        $res.Ok = $true
    } catch {
        $ex = $_.Exception
        while ($ex -is [System.Management.Automation.MethodInvocationException] -and $ex.InnerException) { $ex = $ex.InnerException }
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
        if ($ex -is [System.OperationCanceledException]) { $res.Message = '保存を中止しました。' }
        elseif ($ex -is [System.UnauthorizedAccessException]) { $res.Message = 'ファイルに書き込めません（読み取り専用のファイルか、書き込みの権限がありません）。' + "`r`n" + $target }
        else { $res.Message = 'ファイルに書き込めません。Excel などのアプリでファイルを開いている場合は閉じてから、もう一度保存してください。' + "`r`n`r`n" + $target + "`r`n（" + $ex.Message + '）' }
    }
    return $res
}

# ----------------------------------------------------------------------------- 画面: JMeter での読み込みの確認
function Invoke-Check([switch]$Quiet, [switch]$Show) {
    $App = $script:App
    $d = $App.Doc
    if ($null -eq $d) { return }
    Complete-Edits
    $App.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        $chk = Invoke-CheckJob $d $false 'JMeter 読み込みチェック中'
    } finally { $App.Form.Cursor = [System.Windows.Forms.Cursors]::Default }
    if ($null -eq $chk) { Set-Message 'JMeter チェックを中止しました'; return }
    $cr = $chk.Cr
    Set-CheckResult $cr
    if ($Show) { [void](Show-CheckDialog $cr 'check') }
}
function Set-CheckResult($cr) {
    $App = $script:App
    $App.LastCheck = $cr
    $App.CheckStale = $false
    Update-CheckStatus
}
function Update-CheckStatus {
    $App = $script:App
    $lbl = $App.Ctl.StCheck
    $banner = $App.Ctl.Banner
    $cr = $App.LastCheck
    if ($null -eq $App.Doc -or $null -eq $cr) { $lbl.Text = 'JMeter チェック: -'; $lbl.ForeColor = [JmCsvEditor.Theme]::Muted; $banner.Visible = $false; return }
    if ($App.CheckStale) {
        $lbl.Text = 'JMeter チェック: 編集後は未確認（F5）'
        $lbl.ForeColor = [JmCsvEditor.Theme]::Muted
        return
    }
    if ($cr.Errors -gt 0 -or $cr.Warnings -gt 0) {
        $t = 'JMeter チェック: ' + (Get-CountText $cr)
        $lbl.Text = $t
        $lbl.ForeColor = [JmCsvEditor.Theme]::Warn
        $App.Ctl.BannerText.Text = 'JMeter で読み込むと問題があります（' + (Get-CountText $cr) + '）: ' + (@($cr.Issues | Where-Object { $_.Level -ge 1 } | Select-Object -First 2 | ForEach-Object { $_.Title }) -join ' / ')
        $banner.Visible = $true
    } else {
        $lbl.Text = 'JMeter チェック: 問題なし'
        $lbl.ForeColor = [JmCsvEditor.Theme]::Accent
        $banner.Visible = $false
    }
}
function Get-CountText($cr) {
    $p = @()
    if ($cr.Errors -gt 0) { $p += ('エラー ' + $cr.Errors + ' 件') }
    if ($cr.Warnings -gt 0) { $p += ('警告 ' + $cr.Warnings + ' 件') }
    return ($p -join '・')
}
function Invoke-Fixes($codes, $cr) {
    $App = $script:App
    $d = $App.Doc
    if ($null -eq $d -or $d.ReadOnly) { Set-Message '読み取り専用のため修正案を適用できません'; return }
    $list = New-Object 'System.Collections.Generic.List[string]'
    $enc = $null
    foreach ($c in $codes) {
        if ($c -eq 'SET_ENC_UTF8') { $enc = 'UTF-8' }
        elseif ($c -eq 'SET_ENC_JMETER') { $enc = [JmCsvEditor.Codec]::SaveKeyForJava($d.S.FileEncoding) }
        else { $list.Add([string]$c) }
    }
    if ($enc) { $d.SaveEncKey = $enc; Update-EncodingMenu }
    $n = 0
    if ($list.Count -gt 0) { $n = $d.ApplyFixes($list, $cr.Issues) }
    Update-Title
    Update-Status
    $m = '修正案を適用しました'
    if ($n -gt 0) { $m += '（' + $n.ToString('N0') + ' 件。元に戻す: Ctrl+Z）' }
    if ($enc) { $m += '。保存する文字コード: ' + [JmCsvEditor.Codec]::EncLabel($enc) }
    Set-Message $m
}
function Show-CheckDialog($cr, [string]$mode) {
    $App = $script:App
    $d = $App.Doc
    if ($mode -eq 'check' -and $App.CheckDlg -and -not $App.CheckDlg.IsDisposed) { $App.CheckDlg.Close() }
    $title = 'JMeter 読み込みチェック'
    if ($mode -eq 'save') { $title = '保存前の確認 - JMeter での読み込み' }
    $f = New-Dialog $title (S 1000) (S 640) -Sizable
    $st = @{ Mode = $mode; Cr = $cr; Result = @{ Action = 'cancel' } }
    $f.Tag = $st
    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = 'Fill'
    $root.Padding = New-Object System.Windows.Forms.Padding((S 14), (S 12), (S 14), (S 10))
    $root.ColumnCount = 1
    $root.RowCount = 3
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))

    # 見出し
    $head = New-Object System.Windows.Forms.TableLayoutPanel
    $head.AutoSize = $true
    $head.Dock = 'Top'
    $head.ColumnCount = 2
    [void]$head.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    [void]$head.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    $pb = New-Object System.Windows.Forms.PictureBox
    $pb.SizeMode = 'AutoSize'
    $pb.Margin = New-Object System.Windows.Forms.Padding(0, (S 2), (S 12), 0)
    $head.Controls.Add($pb, 0, 0)
    $head.SetRowSpan($pb, 2)
    $sum = New-Label '' 'bold'
    $sum.Margin = New-Object System.Windows.Forms.Padding(0, (S 2), 0, (S 2))
    $head.Controls.Add($sum, 1, 0)
    $desc = New-Label '' 'muted'
    $desc.AutoSize = $true
    $desc.MaximumSize = New-Object System.Drawing.Size((S 900), 0)
    $desc.Margin = New-Object System.Windows.Forms.Padding(0, (S 2), 0, (S 8))
    $head.Controls.Add($desc, 1, 1)
    $root.Controls.Add($head, 0, 0)
    $st.Icon = $pb; $st.Summary = $sum; $st.Desc = $desc

    # 問題の一覧と、選んだ問題の説明・場所
    $split = New-Object System.Windows.Forms.SplitContainer
    $split.Dock = 'Fill'
    $split.Orientation = 'Horizontal'
    $split.BackColor = [JmCsvEditor.Theme]::Border
    $split.Panel1.BackColor = [JmCsvEditor.Theme]::Back
    $split.Panel2.BackColor = [JmCsvEditor.Theme]::Back
    $split.SplitterWidth = S 6
    $grid = New-Object System.Windows.Forms.DataGridView
    Set-PlainGridStyle $grid
    $grid.Dock = 'Fill'
    $chk = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
    $chk.HeaderText = '修正'
    $chk.Width = S 52
    [void]$grid.Columns.Add($chk)
    foreach ($h in @(@('重要度', 70), @('内容', 0), @('件数', 64), @('場所', 230), @('修正案', 260))) {
        $c = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
        $c.HeaderText = $h[0]
        $c.ReadOnly = $true
        $c.SortMode = 'NotSortable'
        if ($h[1] -eq 0) { $c.AutoSizeMode = 'Fill'; $c.MinimumWidth = S 200 } else { $c.Width = S $h[1] }
        [void]$grid.Columns.Add($c)
    }
    $grid.Columns[3].DefaultCellStyle.Alignment = 'MiddleRight'
    $grid.Add_CurrentCellDirtyStateChanged({ if ($this.IsCurrentCellDirty) { [void]$this.CommitEdit('CurrentCellChange') } })
    $grid.Add_SelectionChanged({ Update-CheckDialogDetail $this.FindForm() })
    $grid.Add_CellValueChanged({ Update-CheckDialogButtons $this.FindForm() })
    $split.Panel1.Controls.Add($grid)
    $st.Grid = $grid

    $lower = New-Object System.Windows.Forms.TableLayoutPanel
    $lower.Dock = 'Fill'
    $lower.ColumnCount = 1
    $lower.RowCount = 2
    [void]$lower.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    [void]$lower.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
    $detail = New-Object System.Windows.Forms.TextBox
    $detail.Multiline = $true
    $detail.ReadOnly = $true
    $detail.BorderStyle = 'None'
    $detail.BackColor = [JmCsvEditor.Theme]::Panel
    $detail.ScrollBars = 'Vertical'
    $detail.Dock = 'Top'
    $detail.Height = S 92
    $detail.Margin = New-Object System.Windows.Forms.Padding(0, (S 6), 0, (S 6))
    $lower.Controls.Add($detail, 0, 0)
    $locs = New-Object JmCsvEditor.LocGrid
    Set-PlainGridStyle $locs
    $locs.Dock = 'Fill'
    foreach ($h in @(@('データ行', 90), @('ファイルの行', 100), @('列（変数名）', 220), @('補足', 0))) {
        $c = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
        $c.HeaderText = $h[0]
        $c.ReadOnly = $true
        $c.SortMode = 'NotSortable'
        if ($h[1] -eq 0) { $c.AutoSizeMode = 'Fill' } else { $c.Width = S $h[1] }
        [void]$locs.Columns.Add($c)
    }
    $locs.Columns[0].DefaultCellStyle.Alignment = 'MiddleRight'
    $locs.Columns[1].DefaultCellStyle.Alignment = 'MiddleRight'
    $locs.Add_CellDoubleClick({ param($s, $e) if ($e.RowIndex -ge 0) { Invoke-CheckDialogJump $this.FindForm() ($this.LocAt($e.RowIndex)) } })
    $locs.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Enter' -and $this.CurrentRow) { $e.Handled = $true; Invoke-CheckDialogJump $this.FindForm() ($this.LocAt($this.CurrentRow.Index)) } })
    $lower.Controls.Add($locs, 0, 1)
    $split.Panel2.Controls.Add($lower)
    $root.Controls.Add($split, 0, 1)
    $st.Detail = $detail; $st.Locs = $locs; $st.Split = $split

    # ボタン
    $bl = New-Flow 'RightToLeft'
    $bl.Dock = 'Fill'
    $bl.WrapContents = $false
    $bl.Margin = New-Object System.Windows.Forms.Padding(0, (S 8), 0, 0)
    if ($mode -eq 'save') {
        $cancel = New-Button 'キャンセル（編集に戻る）'
        $cancel.Add_Click({ $frm = $this.FindForm(); $frm.Tag.Result = @{ Action = 'cancel' }; $frm.Close() })
        $asis = New-Button '修正せずに保存'
        $asis.Add_Click({
                $frm = $this.FindForm()
                if ($frm.Tag.Cr.Errors -gt 0) {
                    $r = Show-Msg ('エラーがあるまま保存すると、JMeter が意図どおりに値を読み込めません。' + "`r`n" + 'このまま保存しますか？') 'YesNo' 'warn'
                    if ($r -ne 'Yes') { return }
                }
                $frm.Tag.Result = @{ Action = 'save' }; $frm.Close()
            })
        $apply = New-Button '選択した修正案を適用して保存' -Primary -Glyph 0xE73E
        $apply.Add_Click({
                $frm = $this.FindForm()
                $codes = Get-CheckDialogCodes $frm
                if ($codes.Count -eq 0) { [void](Show-Msg '適用する修正案を選んでください（一覧の「修正」の列）。' 'OK' 'info'); return }
                $frm.Tag.Result = @{ Action = 'fix'; Codes = $codes }; $frm.Close()
            })
        $bl.Controls.AddRange(@($cancel, $asis, $apply))
        $f.CancelButton = $cancel
        $st.Apply = $apply
    } else {
        $close = New-Button '閉じる'
        $close.Add_Click({ $this.FindForm().Close() })
        $re = New-Button '再チェック' -Glyph 0xE72C
        $re.Add_Click({ $frm = $this.FindForm(); Invoke-Check; $frm.Tag.Cr = $script:App.LastCheck; Fill-CheckDialog $frm })
        $apply = New-Button '選択した修正案を適用' -Primary -Glyph 0xE73E
        $apply.Add_Click({
                $frm = $this.FindForm()
                $codes = Get-CheckDialogCodes $frm
                if ($codes.Count -eq 0) { [void](Show-Msg '適用する修正案を選んでください（一覧の「修正」の列）。' 'OK' 'info'); return }
                Invoke-Fixes $codes $frm.Tag.Cr
                Invoke-Check
                $frm.Tag.Cr = $script:App.LastCheck
                Fill-CheckDialog $frm
            })
        $bl.Controls.AddRange(@($close, $re, $apply))
        $f.CancelButton = $close
        $st.Apply = $apply
    }
    $root.Controls.Add($bl, 0, 2)
    $f.Controls.Add($root)
    $f.Add_Shown({ $this.Tag.Split.SplitterDistance = [int]($this.Tag.Split.Height * 0.48) })
    Fill-CheckDialog $f
    if ($mode -eq 'save') {
        [void]$f.ShowDialog((Get-Owner))
        $r = $st.Result
        $f.Dispose()
        return $r
    }
    $App.CheckDlg = $f
    $f.Show($App.Form)
    return $null
}
function Set-PlainGridStyle($g) {
    $g.BackgroundColor = [JmCsvEditor.Theme]::Back
    $g.BorderStyle = 'FixedSingle'
    $g.GridColor = [JmCsvEditor.Theme]::GridLine
    $g.EnableHeadersVisualStyles = $false
    $g.RowHeadersVisible = $false
    $g.AllowUserToAddRows = $false
    $g.AllowUserToDeleteRows = $false
    $g.AllowUserToResizeRows = $false
    $g.SelectionMode = 'FullRowSelect'
    $g.MultiSelect = $false
    $g.CellBorderStyle = 'SingleHorizontal'
    $g.ColumnHeadersHeightSizeMode = 'DisableResizing'
    $g.ColumnHeadersHeight = $script:App.Font.Height + (S 12)
    $g.RowTemplate.Height = $script:App.Font.Height + (S 10)
    $g.ColumnHeadersDefaultCellStyle.BackColor = [JmCsvEditor.Theme]::Panel2
    $g.ColumnHeadersDefaultCellStyle.ForeColor = [JmCsvEditor.Theme]::Text
    $g.ColumnHeadersDefaultCellStyle.SelectionBackColor = [JmCsvEditor.Theme]::Panel2
    $g.ColumnHeadersDefaultCellStyle.Font = $script:App.FontBold
    $g.DefaultCellStyle.BackColor = [JmCsvEditor.Theme]::Back
    $g.DefaultCellStyle.ForeColor = [JmCsvEditor.Theme]::Text
    $g.DefaultCellStyle.SelectionBackColor = [JmCsvEditor.Theme]::AccentSoft
    $g.DefaultCellStyle.SelectionForeColor = [JmCsvEditor.Theme]::Text
}
function Fill-CheckDialog($f) {
    $App = $script:App
    $st = $f.Tag
    $cr = $st.Cr
    $d = $App.Doc
    $grid = $st.Grid
    $grid.Rows.Clear()
    $st.Locs.Bind($d, $null)
    $st.Detail.Text = ''
    if ($cr.Errors -gt 0) {
        $st.Summary.Text = 'JMeter で読み込むと、意図どおりに変数へ値が設定されない箇所があります（' + (Get-CountText $cr) + '）。'
        $st.Summary.ForeColor = [JmCsvEditor.Theme]::Warn
        $st.Icon.Image = New-Glyph 0xEA39 ([JmCsvEditor.Theme]::Warn) (S 32)
    } elseif ($cr.Warnings -gt 0) {
        $st.Summary.Text = 'JMeter で読み込めますが、確認が必要な箇所があります（警告 ' + $cr.Warnings + ' 件）。'
        $st.Summary.ForeColor = [JmCsvEditor.Theme]::Warn
        $st.Icon.Image = New-Glyph 0xE7BA ([JmCsvEditor.Theme]::Warn) (S 32)
    } else {
        $st.Summary.Text = '問題は見つかりませんでした。JMeter は表の値のとおりに変数へ設定します。'
        $st.Summary.ForeColor = [JmCsvEditor.Theme]::Accent
        $st.Icon.Image = New-Glyph 0xE930 ([JmCsvEditor.Theme]::Accent) (S 32)
    }
    $names = @($cr.Names)
    $nameText = ($names | Select-Object -First 12) -join ', '
    if ($names.Count -gt 12) { $nameText += ' ほか' }
    $src = 'JMX 未連携'
    if ($App.Link) { $src = 'JMX ' + (Get-LinkText $App.Link) }
    $desc = 'JMeter 5.6.3 の CSV Data Set と同じ規則で、保存する内容を読み直した結果です。' + "`r`n" +
    '設定: ' + $d.S.Describe() + '（' + $src + '）' + "`r`n" +
    '変数: ' + $names.Count + ' 個（' + $nameText + '）・データ: ' + $cr.EmuCount.ToString('N0') + ' 回分・保存する文字コード: ' + [JmCsvEditor.Codec]::EncLabel($d.EffectiveSaveEnc)
    $st.Desc.Text = $desc
    $off = $d.HeaderOffset
    foreach ($i in $cr.Issues) {
        $fixText = '（修正案なし）'
        if ($i.FixCode) { $fixText = $i.FixText }
        $cnt = ''
        if ($i.Count -gt 0) { $cnt = $i.Count.ToString('N0') }
        $idx = $grid.Rows.Add(@([bool]($i.FixCode -and $i.FixDefault), $i.LevelText, $i.Title, $cnt, $i.Where($off), $fixText))
        $row = $grid.Rows[$idx]
        $row.Tag = $i
        $c = [JmCsvEditor.Theme]::Accent
        if ($i.Level -ge 1) { $c = [JmCsvEditor.Theme]::Warn }
        $row.Cells[1].Style.ForeColor = $c
        $row.Cells[1].Style.SelectionForeColor = $c
        if ($i.Level -ge 2) { $row.Cells[1].Style.Font = $App.FontBold }
        if (-not $i.FixCode) { $row.Cells[0].ReadOnly = $true; $row.Cells[5].Style.ForeColor = [JmCsvEditor.Theme]::Muted; $row.Cells[0].Style.BackColor = [JmCsvEditor.Theme]::Panel }
    }
    if ($grid.Rows.Count -gt 0) { $grid.CurrentCell = $grid.Rows[0].Cells[2] }
    Update-CheckDialogDetail $f
    Update-CheckDialogButtons $f
}
function Update-CheckDialogDetail($f) {
    $App = $script:App
    $st = $f.Tag
    if ($null -eq $st -or $null -eq $st.Grid) { return }
    $row = $st.Grid.CurrentRow
    if ($null -eq $row) { $st.Locs.Bind($App.Doc, $null); $st.Detail.Text = ''; return }
    $i = $row.Tag
    $d = $App.Doc
    $t = '［' + $i.LevelText + '］' + $i.Title + "`r`n" + $i.Detail
    if ($i.FixCode) { $t += "`r`n修正案: " + $i.FixText }
    else { $t += "`r`n修正案はありません。下の一覧の行をダブルクリックすると、その場所を表示します。" }
    $st.Detail.Text = $t
    $st.Locs.Bind($d, $i.Locs)
}
function Update-CheckDialogButtons($f) {
    $st = $f.Tag
    if ($null -eq $st.Apply) { return }
    $st.Apply.Enabled = ((Get-CheckDialogCodes $f).Count -gt 0)
}
function Get-CheckDialogCodes($f) {
    $codes = New-Object System.Collections.Generic.List[string]
    foreach ($row in $f.Tag.Grid.Rows) {
        $i = $row.Tag
        if ($i.FixCode -and [bool]$row.Cells[0].Value -and -not $codes.Contains($i.FixCode)) { $codes.Add($i.FixCode) }
    }
    return , $codes
}
function Invoke-CheckDialogJump($f, $loc) {
    if ($null -eq $loc) { return }
    $st = $f.Tag
    if ($st.Mode -eq 'save') { $st.Result = @{ Action = 'jump'; Rec = $loc.Rec; Col = $loc.Col }; $f.Close(); return }
    Show-Location $loc.Rec $loc.Col
}
function Show-Location([int]$rec, [int]$col) {
    $App = $script:App
    $d = $App.Doc
    if ($null -eq $d -or $rec -lt 0) { return }
    if ($rec -lt $d.HeaderOffset) {
        if ($App.Ctl.Split.Panel2Collapsed) { $App.Ctl.Split.Panel2Collapsed = $false; $App.Ctl.MiDetail.Checked = $true }
        Show-RowDetail $rec $col
        Set-Message '1 行目（見出し）を右側の詳細に表示しています'
        return
    }
    if (-not $App.Grid.GoTo($rec, $col)) { Set-Message 'その行を表示できません'; return }
    Sync-DetailFromGrid
    [void]$App.Grid.Focus()
}

# ----------------------------------------------------------------------------- 画面: 行の詳細と編集欄
function Sync-DetailFromGrid([switch]$Force) {
    # 左側一覧の現在行・選択行と右側の詳細欄を同期する
    $App = $script:App
    if ($null -eq $App -or $App.Syncing -or $null -eq $App.Doc) { return }
    $g = $App.Grid
    if ($null -eq $g -or $g.IsSyncingSelection) { return }
    $rec = $g.ActiveRec
    $col = $g.CurrentCol
    if ($rec -lt 0) {
        if ($Force -or $App.DetailRec -ne -1 -or $App.Fields.Rec -ne -1) { Show-RowDetail -1 }
        Update-Position
        return
    }
    if ($Force -or $rec -ne $App.DetailRec -or $App.Fields.Rec -ne $rec) {
        Show-RowDetail $rec $col
    } else {
        if ($col -ge 0 -and $col -ne $App.Fields.CurrentField -and $App.Fields.ContainsField($col)) {
            Save-Editor
            $App.Syncing = $true
            try { [void]$App.Fields.SelectField($col) } finally { $App.Syncing = $false }
            Read-EditorField $rec $App.Fields.CurrentField
        }
        Update-DetailHeader
    }
    Update-Position
}
function Show-RowDetail([int]$rec, [int]$preferCol = -1) {
    $App = $script:App
    if ($App.Fields -and $App.Fields.IsCurrentCellInEditMode) {
        if ($App.Fields.Doc -and $App.Fields.Rec -ge 0 -and $App.Fields.Rec -lt $App.Fields.Doc.Recs.Count) {
            [void]$App.Fields.EndEdit()
        } else {
            [void]$App.Fields.CancelEdit()
        }
    }
    Save-Editor
    $d = $App.Doc
    $App.DetailRec = $rec
    $App.Syncing = $true
    try {
        $App.Fields.Bind($d, $rec)
        if ($rec -ge 0) {
            $col = $(if ($preferCol -ge 0) { $preferCol } else { $App.Grid.CurrentCol })
            if ($col -lt 0) { $col = 0 }
            if (-not $App.Fields.SelectField($col) -and $App.Fields.FieldCount -gt 0 -and $App.Fields.CurrentField -lt 0) {
                [void]$App.Fields.SelectFirstField()
            }
        }
    } finally { $App.Syncing = $false }
    Update-DetailHeader
    Read-EditorField $rec $App.Fields.CurrentField
}
function Update-DetailHeader {
    $App = $script:App
    $d = $App.Doc
    $rec = $App.DetailRec
    $t = $App.Ctl.DetailTitle
    $sub = $App.Ctl.DetailSub
    $prob = $App.Ctl.DetailProblem
    if ($null -eq $d -or $rec -lt 0 -or $rec -ge $d.Recs.Count) {
        $t.Text = '行の詳細'
        $sub.Text = '一覧の行を選ぶと、ここに列ごとの値を表示します'
        $prob.Text = ''
        $prob.Visible = $false
        if ($App.Ctl.DetailPrev) { $App.Ctl.DetailPrev.Enabled = $false }
        if ($App.Ctl.DetailNext) { $App.Ctl.DetailNext.Enabled = $false }
        return
    }
    $r = $d.Recs[$rec]
    if ($rec -lt $d.HeaderOffset) {
        $t.Text = '1 行目（見出し）'
        if ($d.S.NamesFromHeader) { $sub.Text = 'JMeter は 1 行目を変数名として読みます。値を変えると変数名が変わります' }
        else { $sub.Text = 'JMeter はこの行を読み飛ばします（変数名は JMX の設定を使います）' }
    } else {
        $t.Text = 'データ ' + ($rec - $d.HeaderOffset + 1).ToString('N0') + ' / ' + $d.DataCount.ToString('N0') + ' 行目'
        if ($r.Orig -eq $null) { $sub.Text = '新しい行（まだ保存していません）' }
        elseif ($r.Line -gt 0) { $sub.Text = '元のファイルの ' + $r.Line.ToString('N0') + ' 行目・' + $r.F.Length + ' 列' + $(if ($r.Changed) { '・変更あり' } else { '' }) }
        else { $sub.Text = $r.F.Length.ToString() + ' 列' }
        if ($App.Grid) {
            $selRows = $App.Grid.SelectedRowCount
            if ($selRows -gt 1) { $sub.Text += '（一覧で ' + $selRows.ToString('N0') + ' 行を選択中・この行を表示）' }
        }
    }
    $p = ''
    if ($rec -ge $d.HeaderOffset) { $p = $d.RowProblemText($r) }
    $prob.Text = $p
    $prob.Visible = [bool]$p
    if ($App.Ctl.DetailPrev -and $App.Ctl.DetailNext) {
        if ($rec -lt $d.HeaderOffset) {
            $App.Ctl.DetailPrev.Enabled = $false
            $App.Ctl.DetailNext.Enabled = ($App.Grid -and $App.Grid.RowCount -gt 0)
        } else {
            $curRow = $(if ($App.Grid) { $App.Grid.RowOf($rec) } else { -1 })
            if ($curRow -lt 0 -and $App.Grid) { $curRow = $App.Grid.ActiveRowIndex }
            $App.Ctl.DetailPrev.Enabled = ($curRow -gt 0)
            $App.Ctl.DetailNext.Enabled = ($App.Grid -and $curRow -ge 0 -and $curRow -lt ($App.Grid.RowCount - 1))
        }
    }
}
function Read-EditorField([int]$rec, [int]$col) {
    $App = $script:App
    $d = $App.Doc
    $ed = $App.Editor
    $App.EdLoading = $true
    try {
        $App.EdRec = $rec
        $App.EdCol = $col
        $App.EdDirty = $false
        if ($null -eq $d -or $rec -lt 0 -or $col -lt 0 -or $rec -ge $d.Recs.Count) {
            $ed.Text = ''
            $ed.ReadOnly = $true
            $ed.BackColor = [JmCsvEditor.Theme]::Panel
            $App.Ctl.FieldTitle.Text = '値の編集'
            $App.Ctl.FieldInfo.Text = '上の一覧で列を選ぶと、ここで値を確認・編集できます'
            $App.Ctl.FieldInfo.ForeColor = [JmCsvEditor.Theme]::Muted
            $App.Ctl.EdApply.Enabled = $false
            $App.Ctl.EdRevert.Enabled = $false
            return
        }
        $v = $d.Recs[$rec].Get($col)
        $nl = $d.Newline
        if ($null -ne $v) {
            if ($v.Contains("`r`n")) { $nl = "`r`n" } elseif ($v.Contains("`n")) { $nl = "`n" } elseif ($v.Contains("`r")) { $nl = "`r" }
        }
        $App.EdNl = $nl
        $base = ''
        if ($null -ne $v) { $base = [regex]::Replace($v, "`r`n|`n|`r", "`r`n") }
        $App.EdBase = $base
        $ed.Text = $base
        $ed.ReadOnly = $d.ReadOnly
        $ed.BackColor = $(if ($d.ReadOnly) { [JmCsvEditor.Theme]::Panel } else { [JmCsvEditor.Theme]::Back })
        $ed.SelectionStart = 0
        $ed.SelectionLength = 0
        $names = $d.VarNames
        $nm = '（変数なし）'
        if ($col -lt $names.Length) { $nm = $names[$col]; if (-not $nm) { $nm = '（空の変数名）' } }
        $App.Ctl.FieldTitle.Text = $nm + '（' + ($col + 1) + ' 列目）'
    } finally { $App.EdLoading = $false }
    Update-EditorInfo
}
function Update-EditorInfo {
    $App = $script:App
    $d = $App.Doc
    $ed = $App.Editor
    $info = $App.Ctl.FieldInfo
    if ($null -eq $d -or $App.EdRec -lt 0 -or $App.EdCol -lt 0) { return }
    $text = $ed.Text
    $value = $text
    if ($App.EdNl -ne "`r`n") { $value = $text.Replace("`r`n", $App.EdNl) }
    $parts = New-Object System.Collections.Generic.List[string]
    $warn = $false
    $missing = ($null -eq $d.Recs[$App.EdRec].Get($App.EdCol))
    if ($missing -and -not $App.EdDirty) { $parts.Add('この行には、この列がありません（入力すると列を追加します）') }
    else {
        $parts.Add($value.Length.ToString('N0') + ' 文字')
        $lines = ([regex]::Matches($text, "`r`n")).Count + 1
        if ($lines -gt 1) { $parts.Add($lines.ToString('N0') + ' 行') }
    }
    if ($d.HasSpecial($value)) { $parts.Add('引用符を解釈しない設定では、改行・区切り文字を含む値は正しく読まれません'); $warn = $true }
    elseif ($value.Length -gt 0 -and ([JmCsvEditor.CsvDoc]::IsSpace($value[0]) -or [JmCsvEditor.CsvDoc]::IsSpace($value[$value.Length - 1]))) { $parts.Add('前後に空白があります') }
    if ($value.Length -lt 500000 -and [JmCsvEditor.Json]::LooksLike($value) -and $value.IndexOf('${') -lt 0) {
        $pos = [JmCsvEditor.Json]::Check($value)
        if ($pos -lt 0) { $parts.Add('JSON: 正しい形式') } else { $parts.Add('JSON: ' + ($pos + 1) + ' 文字目付近に誤り'); $warn = $true }
    }
    if ($App.EdDirty) { $parts.Add('未反映（Ctrl+Enter で反映）') }
    $info.Text = $parts -join '・'
    $info.ForeColor = $(if ($warn) { [JmCsvEditor.Theme]::Warn } elseif ($App.EdDirty) { [JmCsvEditor.Theme]::Accent } else { [JmCsvEditor.Theme]::Muted })
    $App.Ctl.EdApply.Enabled = $App.EdDirty
    $App.Ctl.EdRevert.Enabled = $App.EdDirty
}
function Save-Editor {
    # 編集欄の値を行に反映する（元に戻す: Ctrl+Z）
    $App = $script:App
    if (-not $App -or -not $App.EdDirty) { return }
    $d = $App.Doc
    $App.EdDirty = $false
    if ($null -eq $d -or $App.EdRec -lt 0 -or $App.EdCol -lt 0 -or $App.EdRec -ge $d.Recs.Count) { return }
    $text = $App.Editor.Text
    if ($App.EdNl -ne "`r`n") { $text = $text.Replace("`r`n", $App.EdNl) }
    $App.EdBase = $App.Editor.Text
    [void]$d.SetCell($App.EdRec, $App.EdCol, $text)
    Update-EditorInfo
}
function Undo-Editor {
    $App = $script:App
    if ($App.EdRec -ge 0) { Read-EditorField $App.EdRec $App.EdCol }
}

# ----------------------------------------------------------------------------- 画面: 文書の変更・表示の更新
function On-DocChanged($doc, $e) {
    $App = $script:App
    if (-not [object]::ReferenceEquals($doc, $App.Doc)) { return }
    $App.CheckStale = $true
    $hdrChanged = ($doc.HeaderOffset -eq 1 -and $e.Rec -eq 0)
    if ($e.Structural) {
        if (-not $App.Syncing) { Show-RowDetail $App.Grid.ActiveRec }
    } else {
        if ($App.Fields.Rec -ne $App.DetailRec) {
            $App.Syncing = $true
            try { $App.Fields.Bind($doc, $App.DetailRec) } finally { $App.Syncing = $false }
        } else {
            $App.Fields.Rebuild()
        }
        if (-not $App.EdDirty -and $App.EdRec -ge 0 -and $App.EdRec -lt $doc.Recs.Count -and $App.EdCol -ge 0) {
            $v = $doc.Recs[$App.EdRec].Get($App.EdCol)
            $base = ''
            if ($null -ne $v) { $base = [regex]::Replace($v, "`r`n|`n|`r", "`r`n") }
            if ($hdrChanged -or $base -cne $App.Editor.Text) { Read-EditorField $App.EdRec $App.EdCol }
            else { Update-EditorInfo }
        }
        Update-DetailHeader
    }
    if ($e.ColumnCountChanged -or $hdrChanged) { Update-ColumnLists }
    Update-Title
    Update-Status
    Update-CheckStatus
}
function Update-Title {
    $App = $script:App
    $d = $App.Doc
    $t = $script:ToolName
    if ($d) {
        $name = '新しいファイル'
        if ($d.Path) { $name = [IO.Path]::GetFileName($d.Path) }
        $mark = ''
        if (Test-DocDirty) { $mark = ' *' }
        $ro = ''
        if ($d.ReadOnly) { $ro = '（読み取り専用）' }
        $t = $name + $mark + $ro + ' - ' + $script:ToolName
        if ($d.Path) { $t += ' - ' + [IO.Path]::GetDirectoryName($d.Path) }
    }
    $App.Form.Text = $t
    $canUndo = [bool]($d -and -not $d.ReadOnly -and $d.CanUndo)
    $canRedo = [bool]($d -and -not $d.ReadOnly -and $d.CanRedo)
    $undoLbl = $(if ($canUndo) { $d.UndoLabel } else { '' })
    $redoLbl = $(if ($canRedo) { $d.RedoLabel } else { '' })
    $App.Ctl.TbUndo.Enabled = $canUndo
    $App.Ctl.TbRedo.Enabled = $canRedo
    $App.Ctl.TbUndo.ToolTipText = $(if ($undoLbl) { '元に戻す: ' + $undoLbl + ' (Ctrl+Z)' } else { '元に戻す (Ctrl+Z)' })
    $App.Ctl.TbRedo.ToolTipText = $(if ($redoLbl) { 'やり直し: ' + $redoLbl + ' (Ctrl+Y)' } else { 'やり直し (Ctrl+Y)' })
    if ($App.Ctl.MiUndo) {
        $App.Ctl.MiUndo.Enabled = $canUndo
        $App.Ctl.MiUndo.Text = $(if ($undoLbl) { '元に戻す（' + $undoLbl + '）' } else { '元に戻す' })
    }
    if ($App.Ctl.MiRedo) {
        $App.Ctl.MiRedo.Enabled = $canRedo
        $App.Ctl.MiRedo.Text = $(if ($redoLbl) { 'やり直し（' + $redoLbl + '）' } else { 'やり直し' })
    }
    $App.Ctl.TbSave.Enabled = [bool]$d
    if ($App.Ctl.DocTools) { foreach ($tb in $App.Ctl.DocTools) { $tb.Enabled = [bool]$d } }
    if ($App.Ctl.EditTools) {
        $canEdit = [bool]($d -and -not $d.ReadOnly)
        foreach ($tb in $App.Ctl.EditTools) { $tb.Enabled = $canEdit }
    }
}
function Update-Status {
    $App = $script:App
    $d = $App.Doc
    $c = $App.Ctl
    if ($null -eq $d) {
        $c.StFormat.Text = ''; $c.StSize.Text = ''; $c.StChanged.Text = ''; $c.StEnc.Text = '文字コード'; $c.StNl.Text = '改行'
        $c.ViewCount.Text = ''
        return
    }
    $c.StEnc.Text = [JmCsvEditor.Codec]::EncLabel($d.EffectiveSaveEnc)
    if ($d.SaveEncKey -and $d.SaveEncKey -ne $d.EncKey) { $c.StEnc.ForeColor = [JmCsvEditor.Theme]::Accent; $c.StEnc.Text += '（保存時に変換）' } else { $c.StEnc.ForeColor = [JmCsvEditor.Theme]::Text }
    $nl = switch ($d.Newline) { "`n" { 'LF' } "`r" { 'CR' } default { 'CRLF' } }
    if ($d.NewlineMode -eq 'keep') { $c.StNl.Text = $nl } else { $c.StNl.Text = $d.NewlineMode + '（保存時に変換）' }
    $c.StFormat.Text = [JmCsvEditor.ReadSettings]::DelimName($d.S.Delimiter) + '区切り・引用符' + $(if ($d.S.Quoted) { 'あり' } else { 'なし' })
    $cols = [Math]::Max($d.ColumnCount, $d.VarNames.Length)
    $c.StSize.Text = $d.DataCount.ToString('N0') + ' 行 × ' + $cols + ' 列'
    $ch = $d.ChangedCount()
    $c.StChanged.Text = $(if ($ch -gt 0) { '変更 ' + $ch.ToString('N0') + ' 行' } else { '変更なし' })
    $c.StChanged.ForeColor = $(if ($ch -gt 0) { [JmCsvEditor.Theme]::Accent } else { [JmCsvEditor.Theme]::Muted })
    $g = $App.Grid
    if ($g.IsFiltered) { $c.ViewCount.Text = '表示 ' + $g.RowCount.ToString('N0') + ' / ' + $d.DataCount.ToString('N0') + ' 行'; $c.ViewCount.ForeColor = [JmCsvEditor.Theme]::Accent }
    else { $c.ViewCount.Text = $d.DataCount.ToString('N0') + ' 行'; $c.ViewCount.ForeColor = [JmCsvEditor.Theme]::Muted }
    Update-Position
}
function Update-Position {
    $App = $script:App
    $d = $App.Doc
    $g = $App.Grid
    if ($null -eq $d -or $null -eq $g) { $App.Ctl.StPos.Text = ''; return }
    $rec = $g.ActiveRec
    if ($rec -lt 0) { $App.Ctl.StPos.Text = ''; return }
    $col = $g.CurrentCol
    if ($col -lt 0 -and $App.Fields -and $App.Fields.CurrentField -ge 0) { $col = $App.Fields.CurrentField }
    if ($col -lt 0) { $col = 0 }
    $t = '行 ' + ($rec - $d.HeaderOffset + 1).ToString('N0') + '・列 ' + ($col + 1) + '（' + $g.HeaderName($col) + '）'
    $selRows = $g.SelectedRowCount
    if ($selRows -gt 1) { $t += '・' + $selRows.ToString('N0') + ' 行を選択' }
    elseif ($selRows -eq 1) { $t += '・1 行を選択' }
    elseif ($g.SelectedCells.Count -gt 1) { $t += '・' + $g.SelectedCells.Count.ToString('N0') + ' セルを選択' }
    $App.Ctl.StPos.Text = $t
    $gc = $App.Ctl.GoCol
    if ($col -ge 0 -and $col -lt $gc.Items.Count -and $gc.SelectedIndex -ne $col -and -not $gc.DroppedDown) { $gc.SelectedIndex = $col }
}
function Set-Message([string]$m) {
    $App = $script:App
    if ($App -and $App.Ctl.StMsg) { $App.Ctl.StMsg.Text = $m; $App.Ctl.StMsg.ToolTipText = $m }
}
function Update-ColumnLists {
    $App = $script:App
    $d = $App.Doc
    $fc = $App.Ctl.FilterCol
    $gc = $App.Ctl.GoCol
    $keep = $fc.SelectedIndex
    $fc.BeginUpdate(); $gc.BeginUpdate()
    $fc.Items.Clear(); $gc.Items.Clear()
    [void]$fc.Items.Add('すべての列')
    if ($d) {
        $n = $App.Grid.ColumnCount
        $items = New-Object System.Collections.Generic.List[string]
        for ($k = 0; $k -lt $n; $k++) { $items.Add(([string]($k + 1)) + ': ' + $App.Grid.HeaderName($k)) }
        $arr = $items.ToArray()
        $fc.Items.AddRange($arr)
        $gc.Items.AddRange($arr)
    }
    $fc.EndUpdate(); $gc.EndUpdate()
    if ($keep -ge 0 -and $keep -lt $fc.Items.Count) { $fc.SelectedIndex = $keep } else { $fc.SelectedIndex = 0 }
    $curCol = $App.Grid.CurrentCol
    if ($curCol -ge 0 -and $curCol -lt $gc.Items.Count) { $gc.SelectedIndex = $curCol }
    elseif ($gc.Items.Count -gt 0) { $gc.SelectedIndex = 0 }
}

# ----------------------------------------------------------------------------- 画面: JMeter の読み込み設定
function Update-SettingsBar {
    $App = $script:App
    $d = $App.Doc
    $c = $App.Ctl
    $App.SettingsLoading = $true
    try {
        $on = [bool]$d
        foreach ($x in @($c.SetDelim, $c.SetQuoted, $c.SetEnc, $c.SetVars, $c.SetIgnore)) { $x.Enabled = $on }
        if (-not $on) { $c.LinkLabel.Text = '（ファイルを開いてください）'; $c.SetApply.Enabled = $false; return }
        $s = $d.S
        $c.SetDelim.Text = $s.Delimiter
        $c.SetQuoted.Checked = $s.Quoted
        $c.SetEnc.Text = $s.FileEncoding
        $c.SetVars.Text = $s.VariableNames
        $c.SetIgnore.Checked = $s.IgnoreFirstLine
        foreach ($cb in @($c.SetDelim, $c.SetEnc)) { try { $cb.Select($cb.Text.Length, 0) } catch { } }
        Update-DelimName
        if ($App.Link) {
            $c.LinkLabel.Text = Get-LinkText $App.Link
            $tip = $App.Link.Jmx + "`r`n" + $App.Link.Tree + ' › ' + $App.Link.TestName + "`r`nファイル: " + $App.Link.FileRaw
            if ($App.LinkNote) { $tip += "`r`n" + $App.LinkNote }
            $App.ToolTip.SetToolTip($c.LinkLabel, $tip)
            $c.LinkLabel.LinkColor = [JmCsvEditor.Theme]::Accent
        } else {
            $c.LinkLabel.Text = $(if ($App.LinkNote) { $App.LinkNote } else { 'JMX 未連携（拡張子から推定）' })
            $App.ToolTip.SetToolTip($c.LinkLabel, 'クリックすると、JMX の CSV Data Set を選んで設定を読み込みます')
            $c.LinkLabel.LinkColor = [JmCsvEditor.Theme]::Muted
        }
        $manual = $App.LinkSettings -and ((Get-SettingsKey $App.LinkSettings) -ne (Get-SettingsKey $s))
        $c.SetNote.Text = $(if ($manual -and $App.Link) { '※ JMX と異なる設定で表示・確認しています（JMX は変更しません）' } else { '' })
        $c.SetNote.ForeColor = $(if ($manual -and $App.Link) { [JmCsvEditor.Theme]::Warn } else { [JmCsvEditor.Theme]::Muted })
        $c.SetApply.Enabled = $false
    } finally { $App.SettingsLoading = $false }
}
function Update-DelimName {
    $c = $script:App.Ctl
    $c.SetDelimName.Text = '= ' + [JmCsvEditor.ReadSettings]::DelimName($c.SetDelim.Text)
}
function Get-SettingsFromBar {
    $App = $script:App
    $c = $App.Ctl
    $s = $App.Doc.S.Clone()
    $s.Delimiter = $c.SetDelim.Text
    $s.Quoted = $c.SetQuoted.Checked
    $s.FileEncoding = $c.SetEnc.Text.Trim()
    $s.VariableNames = $c.SetVars.Text
    $s.IgnoreFirstLine = $c.SetIgnore.Checked
    return $s
}
function Update-SettingsApply {
    $App = $script:App
    if ($App.SettingsLoading -or $null -eq $App.Doc) { return }
    Update-DelimName
    $App.Ctl.SetApply.Enabled = ((Get-SettingsKey (Get-SettingsFromBar)) -ne (Get-SettingsKey $App.Doc.S))
}
function Set-ReadSettings($new, [switch]$FromLink) {
    # 区切り文字・引用符を変えた場合は表を読み直す。変数名・1 行目・文字コードは表示と確認だけが変わる
    $App = $script:App
    $d = $App.Doc
    if ($null -eq $d) { return }
    Complete-Edits
    $old = $d.S
    if ($old.DelimText -ne $new.DelimText -or $old.Quoted -ne $new.Quoted) {
        if ($d.Dirty) {
            $r = Show-Msg ('区切り文字・引用符の設定を変えると、表を読み直します。' + "`r`n" + '編集した内容は保ったまま読み直しますが、変更箇所の色分けと「元に戻す」の履歴は消えます。続けますか？') 'YesNo' 'question'
            if ($r -ne 'Yes') { Update-SettingsBar; return }
        }
        $text = $d.Source
        if ($d.Dirty) { $text = $d.Build($false, $null, $null).Text }
        $job = New-Object JmCsvEditor.LoadJob
        $job.Path = $d.Path
        $job.Text = $text
        $job.EncKey = $d.EncKey
        $job.S = $new
        $nd = Invoke-LoadJob $job '読み直し中'
        if ($null -eq $nd) { Update-SettingsBar; return }
        $nd.SaveEncKey = $d.SaveEncKey
        $nd.NewlineMode = $d.NewlineMode
        $nd.DecodeWarning = $d.DecodeWarning
        if ($d.Dirty) { $nd.MarkDirty() }
        Set-Document $nd
    } else {
        $curRec = $App.Grid.ActiveRec
        $curCol = $App.Grid.CurrentCol
        $App.Syncing = $true
        try {
            if ($App.FilterTimer) { $App.FilterTimer.Stop() }
            $App.Ctl.FilterText.Text = ''
            if ($App.FilterTimer) { $App.FilterTimer.Stop() }
            $App.Ctl.FilterChanged.Checked = $false
            $App.Ctl.FilterProblems.Checked = $false
            $App.Ctl.FilterClear.Enabled = $false
            $d.S = $new
            $d.InvalidateNames()
            $App.Grid.Attach($d)
            Update-ColumnLists
            Update-SettingsBar
            if ($App.Grid.RowCount -gt 0) {
                $targetRec = $(if ($curRec -ge $d.HeaderOffset -and $curRec -lt $d.Recs.Count) { $curRec } else { $d.HeaderOffset })
                $targetCol = $(if ($curCol -ge 0 -and $curCol -lt $App.Grid.ColumnCount) { $curCol } else { 0 })
                [void]$App.Grid.GoTo($targetRec, $targetCol)
            }
        } finally { $App.Syncing = $false }
        Sync-DetailFromGrid -Force
        Invoke-Check -Quiet
        Update-Status
    }
    Set-Message ('読み込みの設定を変更しました: ' + $new.Describe())
}
function Show-JmxPicker($candidates, [string]$csvFull, [switch]$Browse) {
    # CSV Data Set の選択（戻り値: 選んだ CSV Data Set / 'none'（連携しない） / $null（キャンセル））
    $App = $script:App
    $f = New-Dialog 'JMX の CSV Data Set から読み込みの設定を選ぶ' (S 1040) (S 520) -Sizable
    $st = @{ Result = $null; Csv = $csvFull; Items = (New-Object System.Collections.Generic.List[object]) }
    $f.Tag = $st
    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = 'Fill'
    $root.Padding = New-Object System.Windows.Forms.Padding((S 14), (S 12), (S 14), (S 10))
    $root.ColumnCount = 1; $root.RowCount = 3
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    $msg = New-Label ('このファイルを読み込む CSV Data Set を選んでください。選んだ設定（区切り文字・引用符・変数名・1 行目・文字コード）で表示し、保存前に確認します。' + "`r`nファイル: " + $csvFull)
    $msg.MaximumSize = New-Object System.Drawing.Size((S 1000), 0)
    $msg.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, (S 8))
    $root.Controls.Add($msg, 0, 0)
    $g = New-Object System.Windows.Forms.DataGridView
    Set-PlainGridStyle $g
    $g.Dock = 'Fill'
    foreach ($h in @(@('JMX', 150), @('場所（スレッドグループなど）', 200), @('CSV Data Set', 170), @('ファイル', 200), @('区切り', 60), @('引用符', 60), @('変数名', 0), @('1 行目を読み飛ばす', 90), @('文字コード', 80), @('有効', 50))) {
        $c = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
        $c.HeaderText = $h[0]; $c.ReadOnly = $true; $c.SortMode = 'NotSortable'
        if ($h[1] -eq 0) { $c.AutoSizeMode = 'Fill'; $c.MinimumWidth = S 120 } else { $c.Width = S $h[1] }
        [void]$g.Columns.Add($c)
    }
    $g.Add_CellDoubleClick({ param($s, $e) if ($e.RowIndex -ge 0) { $frm = $this.FindForm(); $frm.Tag.Result = $this.Rows[$e.RowIndex].Tag; $frm.Close() } })
    $root.Controls.Add($g, 0, 1)
    $st.Grid = $g
    $bl = New-Flow 'RightToLeft'
    $bl.Dock = 'Fill'
    $bl.WrapContents = $false
    $bl.Margin = New-Object System.Windows.Forms.Padding(0, (S 8), 0, 0)
    $cancel = New-Button 'キャンセル'
    $cancel.Add_Click({ $this.FindForm().Close() })
    $none = New-Button '連携しない（拡張子から推定）'
    $none.Add_Click({ $frm = $this.FindForm(); $frm.Tag.Result = 'none'; $frm.Close() })
    $btnBrowse = New-Button 'ほかの JMX を開く…' -Glyph 0xE8E5
    $btnBrowse.Add_Click({
            $frm = $this.FindForm()
            $dlg = New-Object System.Windows.Forms.OpenFileDialog
            $dlg.Title = 'JMX ファイルを開く'
            $dlg.Filter = 'JMeter テスト計画 (*.jmx)|*.jmx|すべてのファイル (*.*)|*.*'
            if ($frm.Tag.Csv) { $dlg.InitialDirectory = [IO.Path]::GetDirectoryName($frm.Tag.Csv) }
            if ($dlg.ShowDialog($frm) -eq 'OK') {
                try { $sets = @(Read-JmxDataSets $dlg.FileName) }
                catch { [void](Show-Msg ('JMX を読み込めません。' + "`r`n" + $_.Exception.Message) 'OK' 'error'); return }
                if ($sets.Count -eq 0) { [void](Show-Msg 'この JMX には CSV Data Set がありません。' 'OK' 'warn'); return }
                Fill-JmxPicker $frm $sets
            }
            $dlg.Dispose()
        })
    $ok = New-Button 'この設定を使う' -Primary -Glyph 0xE73E
    $ok.Add_Click({ $frm = $this.FindForm(); if ($frm.Tag.Grid.CurrentRow) { $frm.Tag.Result = $frm.Tag.Grid.CurrentRow.Tag; $frm.Close() } })
    $bl.Controls.AddRange(@($cancel, $ok, $none, $btnBrowse))
    $root.Controls.Add($bl, 0, 2)
    $f.Controls.Add($root)
    $f.AcceptButton = $ok
    $f.CancelButton = $cancel
    Fill-JmxPicker $f $candidates
    if ($Browse -and @($candidates).Count -eq 0) { $f.Add_Shown({ $this.Tag.BrowseButton.PerformClick() }) }
    $st.BrowseButton = $btnBrowse
    [void]$f.ShowDialog((Get-Owner))
    $r = $st.Result
    $f.Dispose()
    return $r
}
function Fill-JmxPicker($f, $sets) {
    $st = $f.Tag
    $g = $st.Grid
    $g.Rows.Clear()
    foreach ($s in $sets) {
        $match = $st.Csv -and $s.Resolved -and [string]::Equals($s.Resolved, $st.Csv, [StringComparison]::OrdinalIgnoreCase)
        $vars = $s.VariableNames
        if (-not $vars) { $vars = '（1 行目を変数名として読む）' }
        $idx = $g.Rows.Add(@($s.JmxName, $s.Tree, $s.TestName, $s.File, [JmCsvEditor.ReadSettings]::DelimName($s.Delimiter), $(if ($s.Quoted) { '解釈する' } else { 'しない' }), $vars, $(if ($s.IgnoreFirstLine) { 'True' } else { 'False' }), $s.FileEncoding, $(if ($s.Enabled) { '有効' } else { '無効' })))
        $row = $g.Rows[$idx]
        $row.Tag = $s
        if ($match) { $row.DefaultCellStyle.Font = $script:App.FontBold }
        else { $row.DefaultCellStyle.ForeColor = [JmCsvEditor.Theme]::Muted }
        if (-not $s.Enabled) { $row.Cells[9].Style.ForeColor = [JmCsvEditor.Theme]::Warn }
    }
}
function Invoke-JmxLinkMenu {
    $App = $script:App
    $d = $App.Doc
    if ($null -eq $d) { [void](Show-Msg '先にファイルを開いてください。' 'OK' 'info'); return }
    $sets = @()
    if ($d.Path) { $sets = @(Find-JmxDataSets $d.Path) }
    if ($App.Link -and $sets.Count -eq 0) { try { $sets = @(Read-JmxDataSets $App.Link.Jmx) } catch { } }
    $pick = Show-JmxPicker $sets $d.Path -Browse
    if ($null -eq $pick) { return }
    if ($pick -is [string]) {
        $new = New-DefaultSettings $d.Path
        Set-ReadSettings $new
        if ((Get-SettingsKey $App.Doc.S) -ne (Get-SettingsKey $new)) { return }
        $App.Link = $null
        $App.LinkNote = ''
        $App.LinkSettings = $null
        if ($d.Path) { Set-Link $d.Path $null }
        Update-SettingsBar
        return
    }
    $new = ConvertTo-ReadSettings $pick
    Set-ReadSettings $new
    if ((Get-SettingsKey $App.Doc.S) -ne (Get-SettingsKey $new)) { return }
    $App.Link = $pick
    $App.LinkNote = ''
    $App.LinkSettings = $new.Clone()
    if ($d.Path) { Set-Link $d.Path $pick }
    Update-SettingsBar
    if ($d.Path -and $pick.Resolved -and -not [string]::Equals($pick.Resolved, $d.Path, [StringComparison]::OrdinalIgnoreCase)) {
        Set-Message ('選んだ CSV Data Set が読むファイルは ' + $pick.File + ' です（このファイルとは違います）')
    }
}

# ----------------------------------------------------------------------------- 画面: 検索・置換・行へ移動
function Show-FindDialog([switch]$Replace) {
    $App = $script:App
    if ($null -eq $App.Doc) { return }
    $f = $App.FindDlg
    if ($null -eq $f -or $f.IsDisposed) {
        $f = New-Dialog '検索と置換' (S 580) (S 270)
        $st = @{}
        $f.Tag = $st
        $tl = New-Object System.Windows.Forms.TableLayoutPanel
        $tl.Dock = 'Fill'
        $tl.Padding = New-Object System.Windows.Forms.Padding((S 14))
        $tl.ColumnCount = 2
        [void]$tl.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
        [void]$tl.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
        $tl.Controls.Add((New-Label '検索する文字列'), 0, 0)
        $find = New-Object System.Windows.Forms.TextBox
        $find.Dock = 'Fill'
        $tl.Controls.Add($find, 1, 0)
        $tl.Controls.Add((New-Label '置換後の文字列'), 0, 1)
        $repl = New-Object System.Windows.Forms.TextBox
        $repl.Dock = 'Fill'
        $tl.Controls.Add($repl, 1, 1)
        $opts = New-Flow
        $case = New-Object System.Windows.Forms.CheckBox; $case.Text = '大文字と小文字を区別'; $case.AutoSize = $true
        $whole = New-Object System.Windows.Forms.CheckBox; $whole.Text = 'セル全体が一致'; $whole.AutoSize = $true
        $colOnly = New-Object System.Windows.Forms.CheckBox; $colOnly.Text = '選択中の列だけ'; $colOnly.AutoSize = $true
        $opts.Controls.AddRange(@($case, $whole, $colOnly))
        $tl.Controls.Add($opts, 1, 2)
        $res = New-Label '' 'muted'
        $tl.Controls.Add($res, 1, 3)
        $bl = New-Flow
        $b1 = New-Button '次を検索' -Primary
        $b1.Add_Click({ Invoke-Find $this.FindForm() $true })
        $b2 = New-Button '前を検索'
        $b2.Add_Click({ Invoke-Find $this.FindForm() $false })
        $b3 = New-Button '置換'
        $b3.Add_Click({ Invoke-Replace $this.FindForm() $false })
        $b4 = New-Button 'すべて置換'
        $b4.Add_Click({ Invoke-Replace $this.FindForm() $true })
        $b5 = New-Button '閉じる'
        $b5.Add_Click({ $this.FindForm().Hide() })
        $bl.Controls.AddRange(@($b1, $b2, $b3, $b4, $b5))
        $tl.Controls.Add($bl, 0, 4)
        $tl.SetColumnSpan($bl, 2)
        $f.Controls.Add($tl)
        $f.AcceptButton = $b1
        $f.CancelButton = $b5
        $f.Add_FormClosing({ param($s, $e) if ($e.CloseReason -eq 'UserClosing') { $e.Cancel = $true; $this.Hide() } })
        $st.Find = $find; $st.Repl = $repl; $st.Case = $case; $st.Whole = $whole; $st.ColOnly = $colOnly; $st.Result = $res
        $App.FindDlg = $f
    }
    $col = $App.Grid.CurrentCol
    if ($col -ge 0) { $f.Tag.ColOnly.Text = '選択中の列だけ（' + ($col + 1) + ': ' + $App.Grid.HeaderName($col) + '）' }
    else { $f.Tag.ColOnly.Text = '選択中の列だけ' }
    $f.Text = $(if ($Replace) { '置換' } else { '検索' })
    if (-not $f.Visible) { $f.Show($App.Form) }
    $f.Activate()
    if ($Replace -and $f.Tag.Find.Text) { $f.Tag.Repl.Focus(); $f.Tag.Repl.SelectAll() }
    else { $f.Tag.Find.Focus(); $f.Tag.Find.SelectAll() }
}
function Invoke-Find($f, [bool]$forward) {
    $App = $script:App
    $st = $f.Tag
    $t = $st.Find.Text
    if (-not $t) { return }
    $App.LastFind = @{ Text = $t; Case = $st.Case.Checked; Whole = $st.Whole.Checked; ColOnly = $st.ColOnly.Checked }
    if ($App.Grid.FindNext($t, $st.Case.Checked, $st.Whole.Checked, $st.ColOnly.Checked, $forward)) {
        $st.Result.Text = '見つかりました: 行 ' + ($App.Grid.CurrentRec - $App.Doc.HeaderOffset + 1).ToString('N0') + '・列 ' + ($App.Grid.CurrentCol + 1)
        $st.Result.ForeColor = [JmCsvEditor.Theme]::Accent
    } else {
        $st.Result.Text = '見つかりません' + $(if ($App.Grid.IsFiltered) { '（絞り込みで表示している行だけを検索しています）' } else { '' })
        $st.Result.ForeColor = [JmCsvEditor.Theme]::Warn
    }
}
function Invoke-Replace($f, [bool]$all) {
    $App = $script:App
    $st = $f.Tag
    $t = $st.Find.Text
    if (-not $t) { return }
    if ($App.Doc.ReadOnly) { $st.Result.Text = '読み取り専用です'; return }
    if ($all) {
        $n = $App.Grid.ReplaceAll($t, $st.Repl.Text, $st.Case.Checked, $st.Whole.Checked, $st.ColOnly.Checked)
        $scope = $(if ($App.Grid.IsFiltered) { '・絞り込みで表示中の行のみ対象' } else { '' })
        $st.Result.Text = $n.ToString('N0') + ' 件を置換しました（元に戻す: Ctrl+Z' + $scope + '）'
        $st.Result.ForeColor = [JmCsvEditor.Theme]::Accent
        return
    }
    if (-not $App.Grid.ReplaceCurrent($t, $st.Repl.Text, $st.Case.Checked, $st.Whole.Checked)) { Invoke-Find $f $true; return }
    Invoke-Find $f $true
}
function Invoke-FindAgain([bool]$forward) {
    $App = $script:App
    $lf = $App.LastFind
    if ($null -eq $lf) { Show-FindDialog; return }
    if (-not $App.Grid.FindNext($lf.Text, $lf.Case, $lf.Whole, $lf.ColOnly, $forward)) { Set-Message ('「' + $lf.Text + '」は見つかりません') }
    else { Set-Message ('「' + $lf.Text + '」が見つかりました') }
}
function Show-GoToRow {
    $App = $script:App
    $d = $App.Doc
    if ($null -eq $d) { return }
    $v = Show-InputBox '行へ移動' ('データの行番号（1 ～ ' + $d.DataCount.ToString('N0') + '）') '' '先頭に L を付けると、元のファイルの行番号で移動します（例: L120）'
    if ($null -eq $v) { return }
    $v = $v.Trim()
    $n = 0
    if ($v -match '^[Ll]\s*(\d+)$') {
        if (-not [int]::TryParse($Matches[1], [ref]$n) -or $n -lt 1) { Set-Message '行番号の指定が正しくありません'; return }
        $rec = $d.FindRecByLine($n)
        if ($rec -lt $d.HeaderOffset) { Set-Message 'その行はデータ行ではありません'; return }
        if (-not $App.Grid.GoTo($rec, -1)) { Set-Message 'その行を表示できません'; return }
        Sync-DetailFromGrid
    } elseif ([int]::TryParse($v.Replace(',', ''), [ref]$n)) {
        if ($n -lt 1 -or $n -gt $d.DataCount) { Set-Message ('1 ～ ' + $d.DataCount.ToString('N0') + ' の番号を入力してください'); return }
        if (-not $App.Grid.GoTo($n - 1 + $d.HeaderOffset, -1)) { Set-Message 'その行は絞り込みで隠れています'; return }
        Sync-DetailFromGrid
    }
    [void]$App.Grid.Focus()
}

# ----------------------------------------------------------------------------- 画面: 新規作成・列の操作
function New-CsvDocument {
    $App = $script:App
    if (-not (Confirm-Discard)) { return }
    $f = New-Dialog '新しいテストデータ' (S 560) 0
    $f.AutoSize = $true
    $f.AutoSizeMode = 'GrowAndShrink'
    $f.Padding = New-Object System.Windows.Forms.Padding((S 16))
    $fl = New-Flow 'TopDown'
    $fl.WrapContents = $false
    $fl.Controls.Add((New-Label '変数名（カンマ区切り。1 行目に書きます）' 'bold'))
    $names = New-Object System.Windows.Forms.TextBox
    $names.Width = S 520
    $names.Text = 'USER_ID,PASSWORD'
    $fl.Controls.Add($names)
    $fl.Controls.Add((New-Label '形式' 'bold'))
    $r1 = New-Object System.Windows.Forms.RadioButton; $r1.Text = 'CSV（カンマ区切り・引用符を解釈する）: .csv'; $r1.AutoSize = $true; $r1.Checked = $true
    $r2 = New-Object System.Windows.Forms.RadioButton; $r2.Text = 'TSV（タブ区切り・引用符を解釈しない。JSON などの本文向け）: .tsv'; $r2.AutoSize = $true
    $fl.Controls.AddRange(@($r1, $r2))
    $fl.Controls.Add((New-Label '最初の空の行の数（0 行にして自動追加から始めることもできます）' 'bold'))
    $num = New-Object System.Windows.Forms.NumericUpDown
    $num.Minimum = 0; $num.Maximum = 100000; $num.Value = 5
    $fl.Controls.Add($num)
    $bl = New-Flow 'RightToLeft'
    $bl.AutoSize = $false; $bl.Width = S 526; $bl.Height = S 42
    $cancel = New-Button 'キャンセル'; $cancel.DialogResult = 'Cancel'
    $ok = New-Button '作成' -Primary; $ok.DialogResult = 'OK'
    $bl.Controls.AddRange(@($cancel, $ok))
    $fl.Controls.Add($bl)
    $f.Controls.Add($fl)
    $f.AcceptButton = $ok; $f.CancelButton = $cancel
    $r = $f.ShowDialog((Get-Owner))
    $nameText = $names.Text; $tsv = $r2.Checked; $rows = [int]$num.Value
    $f.Dispose()
    if ($r -ne 'OK') { return }
    $list = @($nameText.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($list.Count -eq 0) { $list = @('COLUMN1') }
    $s = New-Object JmCsvEditor.ReadSettings
    if ($tsv) { $s.Delimiter = '\t'; $s.Quoted = $false }
    $d = New-Object JmCsvEditor.CsvDoc
    $d.S = $s
    $d.InitNew([string[]]$list, $rows)
    $App.Link = $null; $App.LinkNote = '新しいファイル'; $App.LinkSettings = $null; $App.FileStamp = $null
    Set-Document $d
    Set-Message '新しいテストデータを作成しました（保存するときに保存先を選びます）'
}
function Get-MenuColumn {
    $App = $script:App
    if ($App.MenuCol -ge 0) { return $App.MenuCol }
    return $App.Grid.CurrentCol
}
function Invoke-InsertColumn([bool]$right) {
    $App = $script:App
    $d = $App.Doc
    if ($null -eq $d -or $d.ReadOnly) { return }
    Complete-Edits
    $col = Get-MenuColumn
    if ($col -lt 0) { $col = 0 }
    $at = $(if ($right) { $col + 1 } else { $col })
    $name = ''
    if ($d.HeaderOffset -eq 1) {
        $name = Show-InputBox '列の挿入' '新しい列の名前（1 行目に書く変数名）' ('NEW_COLUMN' + ($at + 1))
        if ($null -eq $name) { return }
    }
    if (-not $d.S.NamesFromHeader) { [void](Show-Msg ('変数名は JMX の設定（' + $d.S.VariableNames + '）を使っています。列を追加した場合は、JMX の変数名も合わせて変更してください。') 'OK' 'warn') }
    $curRec = $App.Grid.ActiveRec
    if ($curRec -lt $d.HeaderOffset) { $curRec = $d.HeaderOffset }
    $App.Syncing = $true
    try {
        $d.InsertColumn($at, $name)
        $App.Grid.RebuildColumns()
        Update-ColumnLists
        if ($App.Grid.RowCount -gt 0) { [void]$App.Grid.GoTo($curRec, $at) }
    } finally { $App.Syncing = $false }
    Sync-DetailFromGrid -Force
    Set-Message (($at + 1).ToString() + ' 列目に列を挿入しました（元に戻す: Ctrl+Z）')
}
function Invoke-DeleteColumn {
    $App = $script:App
    $d = $App.Doc
    if ($null -eq $d -or $d.ReadOnly) { return }
    Complete-Edits
    $col = Get-MenuColumn
    if ($col -lt 0) { return }
    $r = Show-Msg (($col + 1).ToString() + ' 列目（' + $App.Grid.HeaderName($col) + '）を、すべての行から削除しますか？（元に戻す: Ctrl+Z）') 'YesNo' 'question'
    if ($r -ne 'Yes') { return }
    $curRec = $App.Grid.ActiveRec
    if ($curRec -lt $d.HeaderOffset) { $curRec = $d.HeaderOffset }
    $App.Syncing = $true
    try {
        $d.DeleteColumn($col)
        $App.Grid.RebuildColumns()
        Update-ColumnLists
        if ($App.Grid.RowCount -gt 0) {
            $targetCol = [Math]::Max(0, [Math]::Min($col, $App.Grid.ColumnCount - 1))
            [void]$App.Grid.GoTo($curRec, $targetCol)
        }
    } finally { $App.Syncing = $false }
    Sync-DetailFromGrid -Force
    Set-Message (($col + 1).ToString() + ' 列目を削除しました')
}
function Invoke-RenameColumn {
    $App = $script:App
    $d = $App.Doc
    if ($null -eq $d) { return }
    $col = Get-MenuColumn
    if ($col -lt 0) { return }
    if (-not $d.S.NamesFromHeader) { [void](Show-Msg ('変数名は JMX の CSV Data Set の「変数名」（' + $d.S.VariableNames + '）で決まっています。変数名を変える場合は JMX を変更してください。') 'OK' 'info'); return }
    if ($d.ReadOnly) { Set-Message '読み取り専用です'; return }
    if ($d.HeaderOffset -eq 0) { return }
    $cur = $d.Recs[0].Get($col)
    $v = Show-InputBox '列名（変数名）の変更' (($col + 1).ToString() + ' 列目の変数名') ([string]$cur) 'JMX の中で ${変数名} として参照している名前も合わせて変更してください。'
    if ($null -eq $v) { return }
    [void]$d.SetCell(0, $col, $v)
    Update-ColumnLists
    Set-Message ('変数名を「' + $v + '」に変更しました（元に戻す: Ctrl+Z）')
}
function Set-ReadOnlyMode([bool]$on) {
    $App = $script:App
    $App.ReadOnly = $on
    if ($App.Doc) { $App.Doc.ReadOnly = $on }
    $App.Grid.ReadOnly = $false
    $App.Ctl.TbReadOnly.Checked = $on
    $App.Ctl.MiReadOnly.Checked = $on
    if ($App.EdRec -ge 0) { Read-EditorField $App.EdRec $App.EdCol }
    Update-Title
    Set-Message $(if ($on) { '読み取り専用にしました（誤って編集しないように、編集・貼り付け・行の操作を止めます）' } else { '編集できるようにしました' })
}
function Update-EncodingMenu {
    $App = $script:App
    $d = $App.Doc
    foreach ($mi in $App.Ctl.StEnc.DropDownItems) {
        if ($mi -is [System.Windows.Forms.ToolStripMenuItem] -and $mi.Tag) { $mi.Checked = ($d -and $mi.Tag -eq $d.EffectiveSaveEnc) }
    }
    foreach ($mi in $App.Ctl.StNl.DropDownItems) {
        if ($mi -is [System.Windows.Forms.ToolStripMenuItem] -and $mi.Tag) { $mi.Checked = ($d -and $mi.Tag -eq $d.NewlineMode) }
    }
    Update-Status
    Update-Title
}
# ----------------------------------------------------------------------------- 画面: 行の自動追加・列の一括更新
function New-NumBox([decimal]$min, [decimal]$max, [decimal]$val, [int]$width = 110, [switch]$Comma) {
    $n = New-Object System.Windows.Forms.NumericUpDown
    $n.Minimum = $min
    $n.Maximum = $max
    $clamped = [Math]::Min($max, [Math]::Max($min, $val))
    $n.Value = $clamped
    $n.Width = S $width
    $n.ThousandsSeparator = [bool]$Comma
    $n.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 8), (S 3))
    return $n
}
function Get-NumLong($nud) {
    $v = [long]0
    $txt = $nud.Text
    if ($txt -and [long]::TryParse($txt.Replace(',', '').Trim(), [ref]$v)) {
        $mn = [long]$nud.Minimum
        $mx = [long]$nud.Maximum
        if ($v -lt $mn) { return $mn }
        if ($v -gt $mx) { return $mx }
        return $v
    }
    return [long]$nud.Value
}
function Get-NumInt($nud) {
    $v = Get-NumLong $nud
    if ($v -lt [int]::MinValue) { return [int]::MinValue }
    if ($v -gt [int]::MaxValue) { return [int]::MaxValue }
    return [int]$v
}
function Invoke-AutoAddRows([int]$insertAt, [int]$col, [JmCsvEditor.FillSpec]$spec, [int]$count) {
    $App = $script:App
    $d = $App.Doc
    if ($null -eq $d) { return @{ Ok = $false; Error = 'ファイルが開かれていません。' } }
    if ($d.ReadOnly) { return @{ Ok = $false; Error = '読み取り専用です。' } }
    Complete-Edits
    $err = [JmCsvEditor.DataGenerator]::Validate($spec, $count)
    if ($err) { return @{ Ok = $false; Error = $err } }
    $App.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        $fr = $d.AutoAddRows($insertAt, $col, $spec, $count, $null)
        if ($App.Grid.IsFiltered -and $fr.Added -gt 0) { $App.Grid.PinRange($fr.FirstRec, $fr.Added) }
    } finally { $App.Form.Cursor = [System.Windows.Forms.Cursors]::Default }
    $App.Grid.ClearSelection()
    if ($fr.Added -gt 0) {
        [void]$App.Grid.GoTo([Math]::Max($d.HeaderOffset, $fr.FirstRec), $col)
        $r1 = $fr.FirstRec - $d.HeaderOffset + 1
        $r2 = $fr.LastRec - $d.HeaderOffset + 1
        $App.LastAddedRange = @{ StartRow1 = $r1; EndRow1 = $r2; Count = $fr.Added; Col = $col }
    }
    Sync-DetailFromGrid -Force
    $colLabel = ([string]($col + 1)) + ' 列目（' + $App.Grid.HeaderName($col) + '）'
    Set-Message ('行を自動追加しました（' + $fr.Added.ToString('N0') + ' 行・' + $colLabel + '・他列は空白。元に戻す: Ctrl+Z）')
    return @{ Ok = $true; Result = $fr }
}
function Invoke-UpdateColumn($recIndices, [int]$col, [JmCsvEditor.FillSpec]$spec, [string]$updateMode) {
    $App = $script:App
    $d = $App.Doc
    if ($null -eq $d) { return @{ Ok = $false; Error = 'ファイルが開かれていません。' } }
    if ($d.ReadOnly) { return @{ Ok = $false; Error = '読み取り専用です。' } }
    Complete-Edits
    if ($recIndices -is [System.Collections.Generic.IList[int]]) {
        $list = $recIndices
    } else {
        $list = New-Object 'System.Collections.Generic.List[int]'
        if ($recIndices) { foreach ($x in $recIndices) { $list.Add([int]$x) } }
    }
    if ($list.Count -eq 0) { return @{ Ok = $false; Error = '更新対象の行がありません。' } }
    $um = ($updateMode + '').Trim().ToLowerInvariant()
    if (-not $um) { $um = 'all' }
    $eligible = $d.CountUpdateEligible($list, $col, $um)
    if ($eligible -gt 0) {
        $err = [JmCsvEditor.DataGenerator]::Validate($spec, $eligible)
        if ($err) { return @{ Ok = $false; Error = $err } }
    }
    $App.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        $fr = $d.UpdateColumnValues($list, $col, $spec, $um, $null)
    } finally { $App.Form.Cursor = [System.Windows.Forms.Cursors]::Default }
    if ($fr.FirstRec -ge 0) { [void]$App.Grid.GoTo($fr.FirstRec, $col) }
    Sync-DetailFromGrid -Force
    $colLabel = ([string]($col + 1)) + ' 列目（' + $App.Grid.HeaderName($col) + '）'
    if ($fr.Updated -gt 0) {
        $extra = @()
        if ($fr.Skipped -gt 0) { $extra += ('スキップ ' + $fr.Skipped.ToString('N0') + ' 行') }
        if ($fr.Unchanged -gt 0) { $extra += ('同値 ' + $fr.Unchanged.ToString('N0') + ' 行') }
        $exTxt = $(if ($extra.Count -gt 0) { '・' + ($extra -join '・') } else { '' })
        Set-Message ('列を一括更新しました（更新 ' + $fr.Updated.ToString('N0') + ' 行' + $exTxt + '・' + $colLabel + '。元に戻す: Ctrl+Z）')
    } else {
        Set-Message ('更新されたセルはありませんでした（スキップ ' + $fr.Skipped.ToString('N0') + ' 行・同値 ' + $fr.Unchanged.ToString('N0') + ' 行）')
    }
    return @{ Ok = $true; Result = $fr }
}
function Get-FillSpecFromDialog($f) {
    $st = $f.Tag
    $pats = @('seq', 'prefix-seq', 'random', 'list', 'range', 'fixed')
    $pi = [Math]::Max(0, [Math]::Min($pats.Count - 1, $st.PatBox.SelectedIndex))
    $spec = New-Object JmCsvEditor.FillSpec
    $spec.Pattern = $pats[$pi]
    switch ($spec.Pattern) {
        'seq' {
            $spec.Start = Get-NumLong $st.SeqStart
            $spec.Step = Get-NumLong $st.SeqStep
            $spec.PadWidth = Get-NumInt $st.SeqPad
            $spec.RepeatEach = Get-NumInt $st.SeqRepeat
        }
        'prefix-seq' {
            $spec.Prefix = $st.SeqPrefix.Text
            $spec.Suffix = $st.SeqSuffix.Text
            $spec.Start = Get-NumLong $st.SeqStart
            $spec.Step = Get-NumLong $st.SeqStep
            $spec.PadWidth = Get-NumInt $st.SeqPad
            $spec.RepeatEach = Get-NumInt $st.SeqRepeat
        }
        'random' {
            $csList = @('alnum', 'lower-num', 'upper-num', 'alpha', 'lower', 'upper', 'digits', 'hex-lower', 'hex-upper', 'uuid', 'custom')
            $ci = [Math]::Max(0, [Math]::Min($csList.Count - 1, $st.RndCharset.SelectedIndex))
            $spec.Charset = $csList[$ci]
            $spec.CustomChars = $st.RndCustom.Text
            $spec.MinLength = Get-NumInt $st.RndMin
            $spec.MaxLength = Get-NumInt $st.RndMax
            $spec.Prefix = $st.RndPrefix.Text
            $spec.Suffix = $st.RndSuffix.Text
            $spec.Unique = $st.RndUnique.Checked
            $spec.Seed = $st.RndSeed.Text
        }
        'list' {
            $seps = @('lines', ',', '\t')
            $si = [Math]::Max(0, [Math]::Min($seps.Count - 1, $st.LstSep.SelectedIndex))
            $ords = @('cycle', 'bounce', 'random')
            $oi = [Math]::Max(0, [Math]::Min($ords.Count - 1, $st.LstOrder.SelectedIndex))
            $spec.Items = [string[]](Get-FillItemsFromText $st.LstText.Text $seps[$si] $st.LstKeepEmpty.Checked)
            $spec.Order = $ords[$oi]
            $spec.RepeatEach = Get-NumInt $st.LstRepeat
            $spec.Seed = $st.LstSeed.Text
        }
        'range' {
            $ords = @('cycle', 'bounce', 'random')
            $oi = [Math]::Max(0, [Math]::Min($ords.Count - 1, $st.RngOrder.SelectedIndex))
            $spec.Start = Get-NumLong $st.RngStart
            $spec.End = Get-NumLong $st.RngEnd
            $spec.Step = Get-NumLong $st.RngStep
            $spec.PadWidth = Get-NumInt $st.RngPad
            $spec.Order = $ords[$oi]
            $spec.RepeatEach = Get-NumInt $st.RngRepeat
            $spec.Seed = $st.RngSeed.Text
            $spec.Prefix = $st.RngPrefix.Text
            $spec.Suffix = $st.RngSuffix.Text
        }
        'fixed' {
            $spec.FixedValue = $st.FixValue.Text
        }
    }
    return $spec
}
function Get-FillTargetInfo($f) {
    $App = $script:App
    $d = $App.Doc
    $g = $App.Grid
    $st = $f.Tag
    $col = [Math]::Max(0, $st.ColBox.SelectedIndex)
    $mode = $(if ($st.RbAdd.Checked) { 'add' } else { 'update' })
    if ($mode -eq 'add') {
        $cnt = Get-NumInt $st.AddCount
        $posIdx = $st.AddPos.SelectedIndex
        $insertAt = $d.Recs.Count
        $curRec = $g.ActiveRec
        if ($posIdx -eq 1) { $insertAt = $(if ($curRec -ge $d.HeaderOffset) { $curRec + 1 } else { $d.Recs.Count }) }
        elseif ($posIdx -eq 2) { $insertAt = $(if ($curRec -ge $d.HeaderOffset) { $curRec } else { $d.HeaderOffset }) }
        elseif ($posIdx -eq 3) { $insertAt = $d.HeaderOffset }
        return @{ Mode = 'add'; Col = $col; Count = $cnt; InsertAt = $insertAt }
    }
    $scopeIdx = $st.UpdScope.SelectedIndex
    $recs = New-Object 'System.Collections.Generic.List[int]'
    if ($scopeIdx -eq 0) { $recs = $d.AllDataRecs() }
    elseif ($scopeIdx -eq 1) { $recs = $g.VisibleRecs() }
    elseif ($scopeIdx -eq 2) { $recs = $g.SelectedRecs() }
    else {
        $r1 = Get-NumInt $st.RowStart
        $r2 = Get-NumInt $st.RowEnd
        $recs = $d.RangeDataRecs($r1, $r2)
    }
    $conds = @('all', 'blank', 'nonblank')
    $ci = [Math]::Max(0, [Math]::Min($conds.Count - 1, $st.UpdCond.SelectedIndex))
    return @{ Mode = 'update'; Col = $col; Recs = $recs; UpdateMode = $conds[$ci] }
}
function Update-FillDialogScopeLabels($f) {
    $App = $script:App
    $d = $App.Doc
    $g = $App.Grid
    $st = $f.Tag
    $dc = $d.DataCount
    $vis = $g.ViewCount
    $sel = $g.SelectedRecCount
    $info = '現在: データ ' + $dc.ToString('N0') + ' 行・' + [Math]::Max($d.ColumnCount, $d.VarNames.Length) + ' 列'
    if ($g.IsFiltered) { $info += '（絞り込み中: ' + $vis.ToString('N0') + ' 行表示）' }
    if ($sel -gt 0) { $info += '・選択中: ' + $sel.ToString('N0') + ' 行' }
    $st.DocInfo.Text = $info

    $keepScope = $st.UpdScope.SelectedIndex
    if ($keepScope -lt 0) { $keepScope = 0 }
    $prevLoad = $st.Loading
    $st.Loading = $true
    try {
        $st.UpdScope.Items.Clear()
        [void]$st.UpdScope.Items.AddRange(@(
                ('すべてのデータ行（' + $dc.ToString('N0') + ' 行）'),
                ('絞り込みで表示中の行（' + $vis.ToString('N0') + ' 行）'),
                ('選択中の行（' + $sel.ToString('N0') + ' 行）'),
                '行番号の範囲を指定'
            ))
        $st.UpdScope.SelectedIndex = $keepScope
        $maxRow = [Math]::Max(1, $dc)
        $st.RowStart.Maximum = $maxRow
        $st.RowEnd.Maximum = $maxRow
        if ($st.RowStart.Value -gt $maxRow) { $st.RowStart.Value = $maxRow }
        if ($st.RowEnd.Value -gt $maxRow) { $st.RowEnd.Value = $maxRow }
    } finally { $st.Loading = $prevLoad }

    $la = $App.LastAddedRange
    if ($la -and $la.EndRow1 -le $dc -and $la.Count -gt 0) {
        $st.LinkLastAdded.Text = '直前に追加した ' + $la.StartRow1.ToString('N0') + '～' + $la.EndRow1.ToString('N0') + ' 行目を別列で一括更新 →'
        $st.LinkLastAdded.Visible = $true
    } else {
        $st.LinkLastAdded.Visible = $false
    }
}
function Update-FillDialogLayout($f) {
    $st = $f.Tag
    $isAdd = $st.RbAdd.Checked
    $st.RbAdd.Font = $(if ($isAdd) { $script:App.FontBold } else { $script:App.Font })
    $st.RbUpd.Font = $(if (-not $isAdd) { $script:App.FontBold } else { $script:App.Font })
    $st.RbAdd.ForeColor = $(if ($isAdd) { [JmCsvEditor.Theme]::Accent } else { [JmCsvEditor.Theme]::Text })
    $st.RbUpd.ForeColor = $(if (-not $isAdd) { [JmCsvEditor.Theme]::Accent } else { [JmCsvEditor.Theme]::Text })
    $st.AddOpts.Visible = $isAdd
    $st.UpdOpts.Visible = (-not $isAdd)
    $st.RangeBox.Visible = ((-not $isAdd) -and ($st.UpdScope.SelectedIndex -eq 3))
    $st.BtnExec.Text = $(if ($isAdd) { '行を追加して閉じる' } else { '列を更新して閉じる' })

    $pi = $st.PatBox.SelectedIndex
    $st.PnlSeq.Visible = ($pi -eq 0 -or $pi -eq 1)
    $st.SeqFixRow.Visible = ($pi -eq 1)
    $st.PnlRand.Visible = ($pi -eq 2)
    $st.PnlList.Visible = ($pi -eq 3)
    $st.PnlRange.Visible = ($pi -eq 4)
    $st.PnlFixed.Visible = ($pi -eq 5)

    $csIdx = $st.RndCharset.SelectedIndex
    $isUuid = ($csIdx -eq 9)
    $isCustom = ($csIdx -eq 10)
    $st.RndCustomRow.Visible = $isCustom
    $st.RndMin.Enabled = (-not $isUuid)
    $st.RndMax.Enabled = (-not $isUuid)
    $st.LstSeed.Enabled = ($st.LstOrder.SelectedIndex -eq 2)
    $st.RngSeed.Enabled = ($st.RngOrder.SelectedIndex -eq 2)
}
function Update-FillDialogPreview($f) {
    $App = $script:App
    $d = $App.Doc
    $st = $f.Tag
    $spec = Get-FillSpecFromDialog $f
    $isAdd = [bool]$st.RbAdd.Checked
    $mode = $(if ($isAdd) { 'add' } else { 'update' })
    $col = [Math]::Max(0, $st.ColBox.SelectedIndex)
    $colName = $App.Grid.HeaderName($col)
    $g = $st.PrevGrid

    if ($spec.Pattern -eq 'list') {
        $st.LstCount.Text = '候補: ' + $spec.Items.Length.ToString('N0') + ' 件'
    }
    $st.BtnRegen.Visible = [JmCsvEditor.DataGenerator]::IsRandomPattern($spec)

    if ($st.PrevMode -ne $mode) {
        $g.Rows.Clear()
        $g.Columns.Clear()
        if ($isAdd) {
            foreach ($h in @(@('追加行', 90), @('生成される値', 0), @('他の列', 210))) {
                $c = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
                $c.HeaderText = $h[0]; $c.ReadOnly = $true; $c.SortMode = 'NotSortable'
                if ($h[1] -eq 0) { $c.AutoSizeMode = 'Fill'; $c.MinimumWidth = S 180 } else { $c.Width = S $h[1] }
                [void]$g.Columns.Add($c)
            }
            $g.Columns[0].DefaultCellStyle.Alignment = 'MiddleRight'
        } else {
            foreach ($h in @(@('データ行', 86), @('現在の値', 220), @('更新後の値', 0), @('状態', 100))) {
                $c = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
                $c.HeaderText = $h[0]; $c.ReadOnly = $true; $c.SortMode = 'NotSortable'
                if ($h[1] -eq 0) { $c.AutoSizeMode = 'Fill'; $c.MinimumWidth = S 180 } else { $c.Width = S $h[1] }
                [void]$g.Columns.Add($c)
            }
            $g.Columns[0].DefaultCellStyle.Alignment = 'MiddleRight'
        }
        $st.PrevMode = $mode
    }
    if ($isAdd) { $g.Columns[1].HeaderText = '対象列（' + ($col + 1) + ': ' + $colName + '）' }
    else { $g.Columns[2].HeaderText = '更新後の値（' + ($col + 1) + ': ' + $colName + '）' }

    $g.Rows.Clear()
    $st.PrevWarn.Visible = $false
    $st.PrevWarn.Text = ''

    $fmtVal = {
        param($s)
        if ($null -eq $s -or $s.Length -eq 0) { return '（空白）' }
        if ([JmCsvEditor.CsvGrid]::NeedsDetail($s)) { return [JmCsvEditor.CsvGrid]::Display($s) }
        return $s
    }

    if ($isAdd) {
        $target = Get-FillTargetInfo $f
        $cnt = $target.Count
        $err = [JmCsvEditor.DataGenerator]::Validate($spec, $cnt)
        if ($err) {
            $st.PrevSummary.Text = '設定を確認してください'
            $st.PrevSummary.ForeColor = [JmCsvEditor.Theme]::Warn
            $st.PrevWarn.Text = $err
            $st.PrevWarn.Visible = $true
            $st.BtnExec.Enabled = $false
            $st.BtnApply.Enabled = $false
            return
        }
        $idxList = New-Object 'System.Collections.Generic.List[int]'
        $hasGap = ($cnt -gt 11)
        if (-not $hasGap) {
            for ($i = 0; $i -lt $cnt; $i++) { $idxList.Add($i) }
        } else {
            for ($i = 0; $i -lt 8; $i++) { $idxList.Add($i) }
            for ($i = $cnt - 3; $i -lt $cnt; $i++) { $idxList.Add($i) }
        }
        $vals = [JmCsvEditor.DataGenerator]::PreviewIndices($spec, $cnt, $idxList.ToArray())
        $otherCols = [Math]::Max(0, [Math]::Max($d.ExpectedColumns, $col + 1) - 1)
        $otherTxt = $(if ($otherCols -gt 0) { 'すべて空白（' + $otherCols + ' 列）' } else { '（他列なし）' })
        $startDataRow = ($target.InsertAt - $d.HeaderOffset) + 1
        if ($d.Recs.Count -eq 0 -and $d.S.HasHeader) { $startDataRow = 1 }
        for ($k = 0; $k -lt $idxList.Count; $k++) {
            if ($hasGap -and $k -eq 8) {
                $gi = $g.Rows.Add(@('…', ('中略（' + ($cnt - 11).ToString('N0') + ' 行）'), ''))
                $g.Rows[$gi].DefaultCellStyle.ForeColor = [JmCsvEditor.Theme]::Muted
                $g.Rows[$gi].DefaultCellStyle.BackColor = [JmCsvEditor.Theme]::Panel
            }
            $seqIdx = $idxList[$k]
            $rowNum = ($startDataRow + $seqIdx).ToString('N0') + ' 行目'
            $v = $vals[$k]
            $ri = $g.Rows.Add(@($rowNum, (& $fmtVal $v), $otherTxt))
            if ([string]::IsNullOrEmpty($v)) { $g.Rows[$ri].Cells[1].Style.ForeColor = [JmCsvEditor.Theme]::Muted }
            $g.Rows[$ri].Cells[2].Style.ForeColor = [JmCsvEditor.Theme]::Muted
        }
        $docWarn = [JmCsvEditor.DataGenerator]::CheckForDoc($d, $vals)
        if ($docWarn) { $st.PrevWarn.Text = $docWarn; $st.PrevWarn.Visible = $true }
        $st.PrevSummary.Text = $cnt.ToString('N0') + ' 行を追加（対象: ' + ($col + 1) + ': ' + $colName + '・他 ' + $otherCols + ' 列は空白）— ' + [JmCsvEditor.DataGenerator]::Describe($spec)
        $st.PrevSummary.ForeColor = [JmCsvEditor.Theme]::Accent
        $st.BtnExec.Enabled = $true
        $st.BtnApply.Enabled = $true
        return
    }

    # Update mode（C# 側でゼロ確保集計＋先頭/末尾サンプリングし、30 万行でもキー入力ごとに即座に応答する）
    $scopeIdx = $st.UpdScope.SelectedIndex
    $conds = @('all', 'blank', 'nonblank')
    $ci = [Math]::Max(0, [Math]::Min($conds.Count - 1, $st.UpdCond.SelectedIndex))
    $um = $conds[$ci]
    $recList = $null
    $rangeStartRec = 0
    $rangeCount = 0
    if ($scopeIdx -eq 0 -or ($scopeIdx -eq 1 -and -not $App.Grid.IsFiltered)) {
        $rangeStartRec = $d.HeaderOffset
        $rangeCount = $d.DataCount
    } elseif ($scopeIdx -eq 1) {
        $recList = $App.Grid.VisibleRecs()
    } elseif ($scopeIdx -eq 2) {
        $recList = $App.Grid.SelectedRecs()
    } else {
        $dc = $d.DataCount
        if ($dc -gt 0) {
            $r1 = Get-NumInt $st.RowStart
            $r2 = Get-NumInt $st.RowEnd
            $a = $(if ($r1 -le 0) { 1 } else { $r1 })
            $b = $(if ($r2 -le 0) { $dc } else { $r2 })
            if ($r1 -gt 0 -and $r2 -gt 0 -and $a -gt $b) { $t = $a; $a = $b; $b = $t }
            if ($a -lt 1) { $a = 1 }
            if ($b -gt $dc) { $b = $dc }
            if ($a -le $b) {
                $rangeStartRec = $d.HeaderOffset + $a - 1
                $rangeCount = $b - $a + 1
            }
        }
    }
    $info = $d.BuildUpdatePreview($recList, $rangeStartRec, $rangeCount, $col, $um)
    if ($info.TotalCount -eq 0) {
        $st.PrevSummary.Text = $(if ($d.DataCount -eq 0) { 'データ行がありません（「行を自動追加」で行を追加してください）' } else { '選択した範囲にデータ行がありません' })
        $st.PrevSummary.ForeColor = [JmCsvEditor.Theme]::Warn
        $st.BtnExec.Enabled = $false
        $st.BtnApply.Enabled = $false
        return
    }
    if ($info.EligibleCount -eq 0) {
        $st.PrevSummary.Text = '更新条件に一致するセルがありません（対象 ' + $info.TotalCount.ToString('N0') + ' 行すべてスキップ）'
        $st.PrevSummary.ForeColor = [JmCsvEditor.Theme]::Warn
        $st.BtnExec.Enabled = $false
        $st.BtnApply.Enabled = $false
        return
    }
    $valCount = [Math]::Max(1, $info.EligibleCount)
    $err = [JmCsvEditor.DataGenerator]::Validate($spec, $valCount)
    if ($err) {
        $st.PrevSummary.Text = '設定を確認してください'
        $st.PrevSummary.ForeColor = [JmCsvEditor.Theme]::Warn
        $st.PrevWarn.Text = $err
        $st.PrevWarn.Visible = $true
        $st.BtnExec.Enabled = $false
        $st.BtnApply.Enabled = $false
        return
    }
    $needIdx = New-Object 'System.Collections.Generic.List[int]'
    for ($k = 0; $k -lt $info.SampleGenIdx.Length; $k++) { if ($info.SampleGenIdx[$k] -ge 0) { $needIdx.Add($info.SampleGenIdx[$k]) } }
    $genVals = @()
    if ($needIdx.Count -gt 0) { $genVals = [JmCsvEditor.DataGenerator]::PreviewIndices($spec, $valCount, $needIdx.ToArray()) }

    $vPtr = 0
    for ($k = 0; $k -lt $info.SampleRecs.Length; $k++) {
        if ($info.HasGap -and $k -eq 8) {
            $gi = $g.Rows.Add(@('…', '', ('中略（対象 ' + $info.TotalCount.ToString('N0') + ' 行）'), ''))
            $g.Rows[$gi].DefaultCellStyle.ForeColor = [JmCsvEditor.Theme]::Muted
            $g.Rows[$gi].DefaultCellStyle.BackColor = [JmCsvEditor.Theme]::Panel
        }
        $ridx = $info.SampleRecs[$k]
        $dr = ($ridx - $d.HeaderOffset + 1).ToString('N0') + ' 行目'
        $cur = $d.Recs[$ridx].Get($col)
        if ($info.SampleSkipped[$k]) {
            $ri = $g.Rows.Add(@($dr, (& $fmtVal $cur), (& $fmtVal $cur), 'スキップ'))
            $g.Rows[$ri].DefaultCellStyle.ForeColor = [JmCsvEditor.Theme]::Muted
        } else {
            $nv = $genVals[$vPtr]; $vPtr++
            $same = ($col -lt $d.Recs[$ridx].F.Length -and [string]::Equals($cur, $nv))
            $stTxt = $(if ($same) { '同値' } else { '更新' })
            $ri = $g.Rows.Add(@($dr, (& $fmtVal $cur), (& $fmtVal $nv), $stTxt))
            if ([string]::IsNullOrEmpty($cur)) { $g.Rows[$ri].Cells[1].Style.ForeColor = [JmCsvEditor.Theme]::Muted }
            if ([string]::IsNullOrEmpty($nv)) { $g.Rows[$ri].Cells[2].Style.ForeColor = [JmCsvEditor.Theme]::Muted }
            if (-not $same) {
                $g.Rows[$ri].Cells[2].Style.ForeColor = [JmCsvEditor.Theme]::Accent
                $g.Rows[$ri].Cells[3].Style.ForeColor = [JmCsvEditor.Theme]::Accent
                $g.Rows[$ri].Cells[3].Style.Font = $App.FontBold
            } else {
                $g.Rows[$ri].Cells[3].Style.ForeColor = [JmCsvEditor.Theme]::Muted
            }
        }
    }
    if ($genVals.Count -gt 0) {
        $docWarn = [JmCsvEditor.DataGenerator]::CheckForDoc($d, [string[]]$genVals)
        if ($docWarn) { $st.PrevWarn.Text = $docWarn; $st.PrevWarn.Visible = $true }
    }
    $sum = '対象 ' + $info.TotalCount.ToString('N0') + ' 行のうち ' + $info.EligibleCount.ToString('N0') + ' 行に反映'
    if ($info.SkippedCount -gt 0) { $sum += '（スキップ ' + $info.SkippedCount.ToString('N0') + ' 行）' }
    $sum += ' — ' + [JmCsvEditor.DataGenerator]::Describe($spec)
    $st.PrevSummary.Text = $sum
    $st.PrevSummary.ForeColor = [JmCsvEditor.Theme]::Accent
    $st.BtnExec.Enabled = $true
    $st.BtnApply.Enabled = $true
}
function Save-FillDialogSettings($f) {
    $st = $f.Tag
    $script:App.LastFill = @{
        PatIdx       = $st.PatBox.SelectedIndex
        AddCount     = Get-NumInt $st.AddCount
        AddPos       = $st.AddPos.SelectedIndex
        UpdCond      = $st.UpdCond.SelectedIndex
        SeqPrefix    = $st.SeqPrefix.Text
        SeqSuffix    = $st.SeqSuffix.Text
        SeqStart     = Get-NumLong $st.SeqStart
        SeqStep      = Get-NumLong $st.SeqStep
        SeqPad       = Get-NumInt $st.SeqPad
        SeqRepeat    = Get-NumInt $st.SeqRepeat
        RndCharset   = $st.RndCharset.SelectedIndex
        RndCustom    = $st.RndCustom.Text
        RndMin       = Get-NumInt $st.RndMin
        RndMax       = Get-NumInt $st.RndMax
        RndPrefix    = $st.RndPrefix.Text
        RndSuffix    = $st.RndSuffix.Text
        RndUnique    = $st.RndUnique.Checked
        RndSeed      = $st.RndSeed.Text
        LstSep       = $st.LstSep.SelectedIndex
        LstOrder     = $st.LstOrder.SelectedIndex
        LstRepeat    = Get-NumInt $st.LstRepeat
        LstText      = $st.LstText.Text
        LstKeepEmpty = $st.LstKeepEmpty.Checked
        LstSeed      = $st.LstSeed.Text
        RngStart     = Get-NumLong $st.RngStart
        RngEnd       = Get-NumLong $st.RngEnd
        RngStep      = Get-NumLong $st.RngStep
        RngPad       = Get-NumInt $st.RngPad
        RngOrder     = $st.RngOrder.SelectedIndex
        RngRepeat    = Get-NumInt $st.RngRepeat
        RngSeed      = $st.RngSeed.Text
        RngPrefix    = $st.RngPrefix.Text
        RngSuffix    = $st.RngSuffix.Text
        FixValue     = $st.FixValue.Text
    }
}
function Invoke-FillDialogExecute($f, [bool]$closeAfter) {
    $st = $f.Tag
    $spec = Get-FillSpecFromDialog $f
    $target = Get-FillTargetInfo $f
    Save-FillDialogSettings $f
    $res = $null
    if ($target.Mode -eq 'add') {
        $res = Invoke-AutoAddRows $target.InsertAt $target.Col $spec $target.Count
    } else {
        $res = Invoke-UpdateColumn $target.Recs $target.Col $spec $target.UpdateMode
    }
    if (-not $res.Ok) {
        $st.PrevWarn.Text = $res.Error
        $st.PrevWarn.Visible = $true
        return
    }
    $st.Executed = $true
    $st.LastResult = $res.Result
    if ($closeAfter) {
        $f.DialogResult = 'OK'
        $f.Close()
        return
    }
    Update-FillDialogScopeLabels $f
    Update-FillDialogLayout $f
    Update-FillDialogPreview $f
    if ($target.Mode -eq 'add') {
        $st.AppliedNote.Text = '適用しました: ' + $res.Result.Added.ToString('N0') + ' 行を追加（データ ' + $script:App.LastAddedRange.StartRow1.ToString('N0') + '～' + $script:App.LastAddedRange.EndRow1.ToString('N0') + ' 行目）'
    } else {
        $st.AppliedNote.Text = '適用しました: ' + $res.Result.Updated.ToString('N0') + ' 行を更新（スキップ ' + $res.Result.Skipped.ToString('N0') + ' 行・同値 ' + $res.Result.Unchanged.ToString('N0') + ' 行）'
    }
    $st.AppliedNote.Visible = $true
}
function New-FillDialog([string]$InitialMode = 'add', [int]$InitialCol = -1) {
    $App = $script:App
    $d = $App.Doc
    $T = [JmCsvEditor.Theme]
    $f = New-Dialog 'データの自動追加 / 列の一括更新' (S 880) (S 740) -Sizable
    $f.MinimumSize = New-Object System.Drawing.Size((S 720), (S 600))
    $st = @{ Loading = $true; PrevMode = ''; Executed = $false; LastResult = $null }
    $f.Tag = $st

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = 'Fill'
    $root.Padding = New-Object System.Windows.Forms.Padding((S 14), (S 10), (S 14), (S 10))
    $root.ColumnCount = 1
    $root.RowCount = 5
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))

    # ---- 0: モード切替
    $modeBar = New-Object System.Windows.Forms.TableLayoutPanel
    $modeBar.Dock = 'Top'
    $modeBar.AutoSize = $true
    $modeBar.ColumnCount = 1
    $modeBar.BackColor = $T::Panel
    $modeBar.Padding = New-Object System.Windows.Forms.Padding((S 10), (S 8), (S 10), (S 8))
    $modeBar.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, (S 8))
    $modeRow = New-Flow
    $modeRow.Dock = 'Fill'
    $rbAdd = New-Object System.Windows.Forms.RadioButton
    $rbAdd.Text = '行を自動追加（指定列以外は空白で設定）'
    $rbAdd.AutoSize = $true
    $rbAdd.Margin = New-Object System.Windows.Forms.Padding((S 4), (S 2), (S 20), (S 2))
    $rbUpd = New-Object System.Windows.Forms.RadioButton
    $rbUpd.Text = '既存行の指定列を一括更新（他列は維持）'
    $rbUpd.AutoSize = $true
    $rbUpd.Margin = New-Object System.Windows.Forms.Padding((S 4), (S 2), (S 12), (S 2))
    $modeRow.Controls.AddRange(@($rbAdd, $rbUpd))
    $modeBar.Controls.Add($modeRow, 0, 0)
    $infoRow = New-Flow
    $infoRow.Dock = 'Fill'
    $docInfo = New-Label '' 'muted'
    $docInfo.Margin = New-Object System.Windows.Forms.Padding((S 4), (S 2), (S 14), 0)
    $linkLast = New-Object System.Windows.Forms.LinkLabel
    $linkLast.AutoSize = $true
    $linkLast.LinkColor = $T::Accent
    $linkLast.ActiveLinkColor = $T::Accent
    $linkLast.LinkBehavior = 'HoverUnderline'
    $linkLast.Margin = New-Object System.Windows.Forms.Padding((S 4), (S 2), 0, 0)
    $linkLast.Visible = $false
    $infoRow.Controls.AddRange(@($docInfo, $linkLast))
    $modeBar.Controls.Add($infoRow, 0, 1)
    $root.Controls.Add($modeBar, 0, 0)
    $st.RbAdd = $rbAdd; $st.RbUpd = $rbUpd; $st.DocInfo = $docInfo; $st.LinkLastAdded = $linkLast

    # ---- 1: 対象設定（列・行数/挿入位置 または 更新対象範囲/条件）
    $tgtPanel = New-Object System.Windows.Forms.TableLayoutPanel
    $tgtPanel.Dock = 'Top'
    $tgtPanel.AutoSize = $true
    $tgtPanel.ColumnCount = 1
    $tgtPanel.Padding = New-Object System.Windows.Forms.Padding((S 8), (S 4), (S 8), (S 4))
    $tgtPanel.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, (S 6))
    $colRow = New-Flow
    $colRow.Dock = 'Fill'
    $colRow.Controls.Add((New-Label '対象の列' 'bold'))
    $colBox = New-Object System.Windows.Forms.ComboBox
    $colBox.DropDownStyle = 'DropDownList'
    $colBox.Width = S 270
    $colBox.MaxDropDownItems = 25
    $colBox.Margin = New-Object System.Windows.Forms.Padding((S 4), (S 3), (S 14), (S 3))
    $colCount = [Math]::Max(1, $App.Grid.ColumnCount)
    for ($k = 0; $k -lt $colCount; $k++) { [void]$colBox.Items.Add(([string]($k + 1)) + ': ' + $App.Grid.HeaderName($k)) }
    $colRow.Controls.Add($colBox)

    # 追加用オプション
    $addOpts = New-Flow
    $addOpts.Controls.Add((New-Label '追加する行数' 'bold'))
    $addCount = New-NumBox 1 1000000 10 105 -Comma
    $addOpts.Controls.Add($addCount)
    $addOpts.Controls.Add((New-Label '挿入位置'))
    $addPos = New-Object System.Windows.Forms.ComboBox
    $addPos.DropDownStyle = 'DropDownList'
    $addPos.Width = S 175
    $addPos.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 4), (S 3))
    [void]$addPos.Items.AddRange(@('末尾に追加', '選択行の下に挿入', '選択行の上に挿入', '先頭（1 行目）に挿入'))
    $addOpts.Controls.Add($addPos)
    $colRow.Controls.Add($addOpts)
    $tgtPanel.Controls.Add($colRow, 0, 0)

    # 更新用オプション
    $updOpts = New-Flow
    $updOpts.Dock = 'Fill'
    $updOpts.Controls.Add((New-Label '対象の行' 'bold'))
    $updScope = New-Object System.Windows.Forms.ComboBox
    $updScope.DropDownStyle = 'DropDownList'
    $updScope.Width = S 240
    $updScope.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 10), (S 3))
    $updOpts.Controls.Add($updScope)
    $rangeBox = New-Flow
    $rangeBox.Controls.Add((New-Label '開始行'))
    $rowStart = New-NumBox 1 ([Math]::Max(1, $d.DataCount)) 1 82 -Comma
    $rangeBox.Controls.Add($rowStart)
    $rangeBox.Controls.Add((New-Label '～ 終了行'))
    $rowEnd = New-NumBox 1 ([Math]::Max(1, $d.DataCount)) ([Math]::Max(1, $d.DataCount)) 82 -Comma
    $rangeBox.Controls.Add($rowEnd)
    $updOpts.Controls.Add($rangeBox)
    $updOpts.Controls.Add((New-Label '更新条件' 'bold'))
    $updCond = New-Object System.Windows.Forms.ComboBox
    $updCond.DropDownStyle = 'DropDownList'
    $updCond.Width = S 190
    $updCond.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 4), (S 3))
    [void]$updCond.Items.AddRange(@('すべて上書き', '空白セルのみ設定', '値があるセルのみ上書き'))
    $updOpts.Controls.Add($updCond)
    $tgtPanel.Controls.Add($updOpts, 0, 1)
    $root.Controls.Add($tgtPanel, 0, 1)
    $st.ColBox = $colBox; $st.AddOpts = $addOpts; $st.AddCount = $addCount; $st.AddPos = $addPos
    $st.UpdOpts = $updOpts; $st.UpdScope = $updScope; $st.RangeBox = $rangeBox; $st.RowStart = $rowStart; $st.RowEnd = $rowEnd; $st.UpdCond = $updCond

    # ---- 2: 生成パターンと設定パネル
    $patWrap = New-Object System.Windows.Forms.TableLayoutPanel
    $patWrap.Dock = 'Top'
    $patWrap.AutoSize = $true
    $patWrap.ColumnCount = 1
    $patWrap.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, (S 8))
    $patRow = New-Flow
    $patRow.Dock = 'Fill'
    $patRow.Controls.Add((New-Label '生成パターン' 'title'))
    $patBox = New-Object System.Windows.Forms.ComboBox
    $patBox.DropDownStyle = 'DropDownList'
    $patBox.Width = S 420
    $patBox.Margin = New-Object System.Windows.Forms.Padding((S 6), (S 3), (S 8), (S 5))
    [void]$patBox.Items.AddRange(@(
            '連番（1, 2, 3, …）',
            '固定文字列 + 連番（USER_0001, USER_0002, …）',
            'ランダム文字列（英数字・UUID・カスタム文字種）',
            '指定した複数文字列の繰り返し（候補リスト）',
            '指定した範囲数値内での繰り返し（例: 1～10 を繰り返す）',
            '固定文字列（すべて同じ値 / 空欄で一括クリア）'
        ))
    $patRow.Controls.Add($patBox)
    $patWrap.Controls.Add($patRow, 0, 0)

    $paramHost = New-Object System.Windows.Forms.Panel
    $paramHost.Dock = 'Top'
    $paramHost.AutoSize = $true
    $paramHost.AutoSizeMode = 'GrowAndShrink'
    $paramHost.BackColor = $T::Panel
    $paramHost.BorderStyle = 'FixedSingle'
    $paramHost.Padding = New-Object System.Windows.Forms.Padding((S 10), (S 8), (S 10), (S 8))

    # 2a. 連番 / 固定文字列+連番
    $pnlSeq = New-Flow 'TopDown'
    $pnlSeq.WrapContents = $false
    $seqFixRow = New-Flow
    $seqFixRow.Controls.Add((New-Label '接頭辞（前）'))
    $seqPrefix = New-Object System.Windows.Forms.TextBox; $seqPrefix.Width = S 200; $seqPrefix.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 12), (S 3))
    $seqFixRow.Controls.Add($seqPrefix)
    $seqFixRow.Controls.Add((New-Label '接尾辞（後）'))
    $seqSuffix = New-Object System.Windows.Forms.TextBox; $seqSuffix.Width = S 180; $seqSuffix.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 6), (S 3))
    $seqFixRow.Controls.Add($seqSuffix)
    $pnlSeq.Controls.Add($seqFixRow)
    $seqNumRow = New-Flow
    $seqNumRow.Controls.Add((New-Label '開始値'))
    $seqStart = New-NumBox -999999999999 999999999999 1 115
    $seqNumRow.Controls.Add($seqStart)
    $seqNumRow.Controls.Add((New-Label '増分'))
    $seqStep = New-NumBox -999999999 999999999 1 88
    $seqNumRow.Controls.Add($seqStep)
    $seqNumRow.Controls.Add((New-Label 'ゼロ埋め桁数'))
    $seqPad = New-NumBox 0 32 0 65
    $seqNumRow.Controls.Add($seqPad)
    $seqNumRow.Controls.Add((New-Label '各値の連続回数'))
    $seqRepeat = New-NumBox 1 100000 1 75
    $seqNumRow.Controls.Add($seqRepeat)
    $pnlSeq.Controls.Add($seqNumRow)
    $paramHost.Controls.Add($pnlSeq)

    # 2b. ランダム文字列
    $pnlRand = New-Flow 'TopDown'
    $pnlRand.WrapContents = $false
    $rndRow1 = New-Flow
    $rndRow1.Controls.Add((New-Label '文字種'))
    $rndCharset = New-Object System.Windows.Forms.ComboBox
    $rndCharset.DropDownStyle = 'DropDownList'
    $rndCharset.Width = S 250
    $rndCharset.MaxDropDownItems = 12
    $rndCharset.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 12), (S 3))
    [void]$rndCharset.Items.AddRange(@(
            '英数字 (0-9, A-Z, a-z)',
            '英小文字 + 数字 (0-9, a-z)',
            '英大文字 + 数字 (0-9, A-Z)',
            '英字のみ (A-Z, a-z)',
            '英小文字のみ (a-z)',
            '英大文字のみ (A-Z)',
            '数字のみ (0-9)',
            '16進数・小文字 (0-9, a-f)',
            '16進数・大文字 (0-9, A-F)',
            'UUID (v4 形式)',
            'カスタム（使用する文字を指定）'
        ))
    $rndRow1.Controls.Add($rndCharset)
    $rndRow1.Controls.Add((New-Label '最小文字数'))
    $rndMin = New-NumBox 1 10000 8 78
    $rndRow1.Controls.Add($rndMin)
    $rndRow1.Controls.Add((New-Label '最大文字数'))
    $rndMax = New-NumBox 1 10000 8 78
    $rndRow1.Controls.Add($rndMax)
    $pnlRand.Controls.Add($rndRow1)
    $rndCustomRow = New-Flow
    $rndCustomRow.Controls.Add((New-Label '使用文字'))
    $rndCustom = New-Object System.Windows.Forms.TextBox; $rndCustom.Width = S 460; $rndCustom.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 4), (S 3))
    $rndCustomRow.Controls.Add($rndCustom)
    $pnlRand.Controls.Add($rndCustomRow)
    $rndRow3 = New-Flow
    $rndRow3.Controls.Add((New-Label '接頭辞（前）'))
    $rndPrefix = New-Object System.Windows.Forms.TextBox; $rndPrefix.Width = S 130; $rndPrefix.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 10), (S 3))
    $rndRow3.Controls.Add($rndPrefix)
    $rndRow3.Controls.Add((New-Label '接尾辞（後）'))
    $rndSuffix = New-Object System.Windows.Forms.TextBox; $rndSuffix.Width = S 130; $rndSuffix.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 12), (S 3))
    $rndRow3.Controls.Add($rndSuffix)
    $rndUnique = New-Object System.Windows.Forms.CheckBox; $rndUnique.Text = '重複しない'; $rndUnique.AutoSize = $true; $rndUnique.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 6), (S 12), (S 3))
    $rndRow3.Controls.Add($rndUnique)
    $rndRow3.Controls.Add((New-Label 'シード'))
    $rndSeed = New-Object System.Windows.Forms.TextBox; $rndSeed.Width = S 110; $rndSeed.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 4), (S 3))
    $rndRow3.Controls.Add($rndSeed)
    $pnlRand.Controls.Add($rndRow3)
    $paramHost.Controls.Add($pnlRand)

    # 2c. 複数文字列の繰り返し
    $pnlList = New-Flow 'TopDown'
    $pnlList.WrapContents = $false
    $lstRow1 = New-Flow
    $lstRow1.Controls.Add((New-Label '入力区切り'))
    $lstSep = New-Object System.Windows.Forms.ComboBox; $lstSep.DropDownStyle = 'DropDownList'; $lstSep.Width = S 185; $lstSep.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 10), (S 3))
    [void]$lstSep.Items.AddRange(@('改行区切り（1 行 1 候補）', 'カンマ区切り (,)', 'タブ区切り (\t)'))
    $lstRow1.Controls.Add($lstSep)
    $lstRow1.Controls.Add((New-Label '繰り返し順'))
    $lstOrder = New-Object System.Windows.Forms.ComboBox; $lstOrder.DropDownStyle = 'DropDownList'; $lstOrder.Width = S 205; $lstOrder.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 10), (S 3))
    [void]$lstOrder.Items.AddRange(@('先頭に戻る（A→B→C→A…）', '往復（A→B→C→B→A…）', 'ランダム選択'))
    $lstRow1.Controls.Add($lstOrder)
    $lstRow1.Controls.Add((New-Label '各値の連続回数'))
    $lstRepeat = New-NumBox 1 100000 1 75
    $lstRow1.Controls.Add($lstRepeat)
    $pnlList.Controls.Add($lstRow1)
    $lstRow2 = New-Flow
    $lstText = New-Object System.Windows.Forms.TextBox
    $lstText.Multiline = $true
    $lstText.AcceptsReturn = $true
    $lstText.ScrollBars = 'Vertical'
    $lstText.Width = S 560
    $lstText.Height = S 84
    $lstText.Text = "A`r`nB`r`nC"
    $lstText.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 4), (S 10), (S 3))
    $lstText.Add_KeyDown({ param($s, $e) if ($e.Control -and $e.KeyCode -eq 'A') { $e.SuppressKeyPress = $true; $this.SelectAll() } })
    $lstRow2.Controls.Add($lstText)
    $lstSide = New-Flow 'TopDown'
    $lstSide.WrapContents = $false
    $lstCount = New-Label '候補: 3 件' 'bold'
    $lstSide.Controls.Add($lstCount)
    $lstKeepEmpty = New-Object System.Windows.Forms.CheckBox; $lstKeepEmpty.Text = '空の候補を含める'; $lstKeepEmpty.AutoSize = $true; $lstKeepEmpty.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 4), (S 3), (S 4))
    $lstSide.Controls.Add($lstKeepEmpty)
    $lstSeedRow = New-Flow
    $lstSeedRow.Controls.Add((New-Label 'シード'))
    $lstSeed = New-Object System.Windows.Forms.TextBox; $lstSeed.Width = S 110; $lstSeed.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 3), (S 3))
    $lstSeedRow.Controls.Add($lstSeed)
    $lstSide.Controls.Add($lstSeedRow)
    $lstRow2.Controls.Add($lstSide)
    $pnlList.Controls.Add($lstRow2)
    $paramHost.Controls.Add($pnlList)

    # 2d. 範囲数値の繰り返し
    $pnlRange = New-Flow 'TopDown'
    $pnlRange.WrapContents = $false
    $rngRow1 = New-Flow
    $rngRow1.Controls.Add((New-Label '開始値'))
    $rngStart = New-NumBox -999999999999 999999999999 1 110
    $rngRow1.Controls.Add($rngStart)
    $rngRow1.Controls.Add((New-Label '終了値'))
    $rngEnd = New-NumBox -999999999999 999999999999 10 110
    $rngRow1.Controls.Add($rngEnd)
    $rngRow1.Controls.Add((New-Label 'ステップ'))
    $rngStep = New-NumBox 1 999999999 1 82
    $rngRow1.Controls.Add($rngStep)
    $rngRow1.Controls.Add((New-Label 'ゼロ埋め桁数'))
    $rngPad = New-NumBox 0 32 0 65
    $rngRow1.Controls.Add($rngPad)
    $pnlRange.Controls.Add($rngRow1)
    $rngRow2 = New-Flow
    $rngRow2.Controls.Add((New-Label '繰り返し順'))
    $rngOrder = New-Object System.Windows.Forms.ComboBox; $rngOrder.DropDownStyle = 'DropDownList'; $rngOrder.Width = S 210; $rngOrder.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 10), (S 3))
    [void]$rngOrder.Items.AddRange(@('先頭に戻る（1→…→10→1…）', '往復（1→…→10→9→…→1…）', 'ランダム選択'))
    $rngRow2.Controls.Add($rngOrder)
    $rngRow2.Controls.Add((New-Label '各値の連続回数'))
    $rngRepeat = New-NumBox 1 100000 1 75
    $rngRow2.Controls.Add($rngRepeat)
    $rngRow2.Controls.Add((New-Label 'シード'))
    $rngSeed = New-Object System.Windows.Forms.TextBox; $rngSeed.Width = S 110; $rngSeed.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 4), (S 3))
    $rngRow2.Controls.Add($rngSeed)
    $pnlRange.Controls.Add($rngRow2)
    $rngRow3 = New-Flow
    $rngRow3.Controls.Add((New-Label '接頭辞（前）'))
    $rngPrefix = New-Object System.Windows.Forms.TextBox; $rngPrefix.Width = S 160; $rngPrefix.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 10), (S 3))
    $rngRow3.Controls.Add($rngPrefix)
    $rngRow3.Controls.Add((New-Label '接尾辞（後）'))
    $rngSuffix = New-Object System.Windows.Forms.TextBox; $rngSuffix.Width = S 150; $rngSuffix.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 10), (S 3))
    $rngRow3.Controls.Add($rngSuffix)
    $rngRow3.Controls.Add((New-Label '※ 開始値 > 終了値で降順' 'muted'))
    $pnlRange.Controls.Add($rngRow3)
    $paramHost.Controls.Add($pnlRange)

    # 2e. 固定文字列
    $pnlFixed = New-Flow 'TopDown'
    $pnlFixed.WrapContents = $false
    $pnlFixed.Controls.Add((New-Label '設定する固定文字列（空欄のまま実行すると、対象セルを空白に設定します）' 'muted'))
    $fixValue = New-Object System.Windows.Forms.TextBox; $fixValue.Width = S 620; $fixValue.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 4), (S 3), (S 3))
    $pnlFixed.Controls.Add($fixValue)
    $paramHost.Controls.Add($pnlFixed)

    $patWrap.Controls.Add($paramHost, 0, 1)
    $root.Controls.Add($patWrap, 0, 2)
    $st.PatBox = $patBox; $st.ParamHost = $paramHost
    $st.PnlSeq = $pnlSeq; $st.SeqFixRow = $seqFixRow; $st.SeqPrefix = $seqPrefix; $st.SeqSuffix = $seqSuffix
    $st.SeqStart = $seqStart; $st.SeqStep = $seqStep; $st.SeqPad = $seqPad; $st.SeqRepeat = $seqRepeat
    $st.PnlRand = $pnlRand; $st.RndCharset = $rndCharset; $st.RndMin = $rndMin; $st.RndMax = $rndMax
    $st.RndCustomRow = $rndCustomRow; $st.RndCustom = $rndCustom; $st.RndPrefix = $rndPrefix; $st.RndSuffix = $rndSuffix
    $st.RndUnique = $rndUnique; $st.RndSeed = $rndSeed
    $st.PnlList = $pnlList; $st.LstSep = $lstSep; $st.LstOrder = $lstOrder; $st.LstRepeat = $lstRepeat
    $st.LstText = $lstText; $st.LstCount = $lstCount; $st.LstKeepEmpty = $lstKeepEmpty; $st.LstSeed = $lstSeed
    $st.PnlRange = $pnlRange; $st.RngStart = $rngStart; $st.RngEnd = $rngEnd; $st.RngStep = $rngStep; $st.RngPad = $rngPad
    $st.RngOrder = $rngOrder; $st.RngRepeat = $rngRepeat; $st.RngSeed = $rngSeed; $st.RngPrefix = $rngPrefix; $st.RngSuffix = $rngSuffix
    $st.PnlFixed = $pnlFixed; $st.FixValue = $fixValue

    # ---- 3: プレビュー
    $prevWrap = New-Object System.Windows.Forms.TableLayoutPanel
    $prevWrap.Dock = 'Fill'
    $prevWrap.ColumnCount = 1
    $prevWrap.RowCount = 4
    [void]$prevWrap.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    [void]$prevWrap.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    [void]$prevWrap.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    [void]$prevWrap.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
    $prevHead = New-Object System.Windows.Forms.TableLayoutPanel
    $prevHead.Dock = 'Top'
    $prevHead.AutoSize = $true
    $prevHead.ColumnCount = 3
    [void]$prevHead.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    [void]$prevHead.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    [void]$prevHead.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    $prevHead.Controls.Add((New-Label 'プレビュー' 'title'), 0, 0)
    $prevSum = New-Label '' 'accent'
    $prevSum.Margin = New-Object System.Windows.Forms.Padding((S 8), (S 7), (S 8), (S 3))
    $prevHead.Controls.Add($prevSum, 1, 0)
    $btnRegen = New-Button 'プレビュー再生成' -Glyph 0xE72C
    $btnRegen.Margin = New-Object System.Windows.Forms.Padding(0, (S 1), 0, (S 2))
    $btnRegen.Add_Click({ Update-FillDialogPreview $this.FindForm() })
    $prevHead.Controls.Add($btnRegen, 2, 0)
    $prevWrap.Controls.Add($prevHead, 0, 0)
    $prevWarn = New-Label '' 'warnbold'
    $prevWarn.MaximumSize = New-Object System.Drawing.Size((S 820), 0)
    $prevWarn.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 2), (S 3), (S 4))
    $prevWarn.Visible = $false
    $prevWrap.Controls.Add($prevWarn, 0, 1)
    $appliedNote = New-Label '' 'accent'
    $appliedNote.Font = $App.FontBold
    $appliedNote.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 2), (S 3), (S 4))
    $appliedNote.Visible = $false
    $prevWrap.Controls.Add($appliedNote, 0, 2)
    $prevGrid = New-Object System.Windows.Forms.DataGridView
    Set-PlainGridStyle $prevGrid
    $prevGrid.Dock = 'Fill'
    $prevWrap.Controls.Add($prevGrid, 0, 3)
    $root.Controls.Add($prevWrap, 0, 3)
    $st.PrevSummary = $prevSum; $st.BtnRegen = $btnRegen; $st.PrevWarn = $prevWarn; $st.AppliedNote = $appliedNote; $st.PrevGrid = $prevGrid

    # ---- 4: 下部ボタン
    $foot = New-Object System.Windows.Forms.TableLayoutPanel
    $foot.Dock = 'Top'
    $foot.AutoSize = $true
    $foot.ColumnCount = 2
    $foot.Margin = New-Object System.Windows.Forms.Padding(0, (S 8), 0, 0)
    [void]$foot.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    [void]$foot.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    $foot.Controls.Add((New-Label '※ 実行後も Ctrl+Z で 1 回で元に戻せます' 'muted'), 0, 0)
    $bl = New-Flow 'RightToLeft'
    $bl.WrapContents = $false
    $btnClose = New-Button '閉じる'
    $btnClose.Add_Click({ $this.FindForm().Close() })
    $btnApply = New-Button '適用（続けて設定）' -Glyph 0xE710
    $btnApply.Add_Click({ Invoke-FillDialogExecute $this.FindForm() $false })
    $btnExec = New-Button '行を追加して閉じる' -Primary -Glyph 0xE73E
    $btnExec.Add_Click({ Invoke-FillDialogExecute $this.FindForm() $true })
    $bl.Controls.AddRange(@($btnClose, $btnApply, $btnExec))
    $foot.Controls.Add($bl, 1, 0)
    $root.Controls.Add($foot, 0, 4)
    $f.Controls.Add($root)
    $f.AcceptButton = $btnExec
    $f.CancelButton = $btnClose
    $st.BtnClose = $btnClose; $st.BtnApply = $btnApply; $st.BtnExec = $btnExec

    # ---- 初期値と前回設定の復元
    $lf = $App.LastFill
    $rbAdd.Checked = ($InitialMode -ne 'update')
    $rbUpd.Checked = ($InitialMode -eq 'update')
    $initCol = $InitialCol
    if ($initCol -lt 0) { $initCol = [Math]::Max(0, $App.Grid.CurrentCol) }
    if ($initCol -ge $colBox.Items.Count) { $initCol = 0 }
    $colBox.SelectedIndex = $initCol
    $addPos.SelectedIndex = $(if ($lf) { [Math]::Max(0, [Math]::Min(3, [int]$lf.AddPos)) } else { 0 })
    $updCond.SelectedIndex = $(if ($lf) { [Math]::Max(0, [Math]::Min(2, [int]$lf.UpdCond)) } else { 0 })
    $patBox.SelectedIndex = $(if ($lf) { [Math]::Max(0, [Math]::Min(5, [int]$lf.PatIdx)) } else { 0 })
    $rndCharset.SelectedIndex = $(if ($lf) { [Math]::Max(0, [Math]::Min(10, [int]$lf.RndCharset)) } else { 0 })
    $lstSep.SelectedIndex = $(if ($lf) { [Math]::Max(0, [Math]::Min(2, [int]$lf.LstSep)) } else { 0 })
    $lstOrder.SelectedIndex = $(if ($lf) { [Math]::Max(0, [Math]::Min(2, [int]$lf.LstOrder)) } else { 0 })
    $rngOrder.SelectedIndex = $(if ($lf) { [Math]::Max(0, [Math]::Min(2, [int]$lf.RngOrder)) } else { 0 })
    if ($lf) {
        $addCount.Value = [Math]::Min(1000000, [Math]::Max(1, [int]$lf.AddCount))
        $seqPrefix.Text = [string]$lf.SeqPrefix
        $seqSuffix.Text = [string]$lf.SeqSuffix
        $seqStart.Value = [Math]::Min(999999999999, [Math]::Max(-999999999999, [long]$lf.SeqStart))
        $seqStep.Value = [Math]::Min(999999999, [Math]::Max(-999999999, [long]$lf.SeqStep))
        $seqPad.Value = [Math]::Min(32, [Math]::Max(0, [int]$lf.SeqPad))
        $seqRepeat.Value = [Math]::Min(100000, [Math]::Max(1, [int]$lf.SeqRepeat))
        $rndCustom.Text = [string]$lf.RndCustom
        $rndMin.Value = [Math]::Min(10000, [Math]::Max(1, [int]$lf.RndMin))
        $rndMax.Value = [Math]::Min(10000, [Math]::Max([int]$rndMin.Value, [int]$lf.RndMax))
        $rndPrefix.Text = [string]$lf.RndPrefix
        $rndSuffix.Text = [string]$lf.RndSuffix
        $rndUnique.Checked = [bool]$lf.RndUnique
        $rndSeed.Text = [string]$lf.RndSeed
        $lstRepeat.Value = [Math]::Min(100000, [Math]::Max(1, [int]$lf.LstRepeat))
        if ($null -ne $lf.LstText) { $lstText.Text = [string]$lf.LstText }
        $lstKeepEmpty.Checked = [bool]$lf.LstKeepEmpty
        $lstSeed.Text = [string]$lf.LstSeed
        $rngStart.Value = [Math]::Min(999999999999, [Math]::Max(-999999999999, [long]$lf.RngStart))
        $rngEnd.Value = [Math]::Min(999999999999, [Math]::Max(-999999999999, [long]$lf.RngEnd))
        $rngStep.Value = [Math]::Min(999999999, [Math]::Max(1, [long]$lf.RngStep))
        $rngPad.Value = [Math]::Min(32, [Math]::Max(0, [int]$lf.RngPad))
        $rngRepeat.Value = [Math]::Min(100000, [Math]::Max(1, [int]$lf.RngRepeat))
        $rngSeed.Text = [string]$lf.RngSeed
        $rngPrefix.Text = [string]$lf.RngPrefix
        $rngSuffix.Text = [string]$lf.RngSuffix
        $fixValue.Text = [string]$lf.FixValue
    }
    Update-FillDialogScopeLabels $f
    if ($App.Grid.IsFiltered) { $updScope.SelectedIndex = 1 }
    elseif ($App.Grid.SelectedRecCount -gt 1) { $updScope.SelectedIndex = 2 }
    else { $updScope.SelectedIndex = 0 }

    # ---- イベントの接続
    $onLayoutAndPreview = {
        $frm = $this.FindForm()
        if ($null -eq $frm -or $null -eq $frm.Tag -or $frm.Tag.Loading) { return }
        $frm.Tag.AppliedNote.Visible = $false
        Update-FillDialogLayout $frm
        Update-FillDialogPreview $frm
    }
    $onPreview = {
        $frm = $this.FindForm()
        if ($null -eq $frm -or $null -eq $frm.Tag -or $frm.Tag.Loading) { return }
        $frm.Tag.AppliedNote.Visible = $false
        Update-FillDialogPreview $frm
    }
    $rbAdd.Add_CheckedChanged($onLayoutAndPreview)
    $rbUpd.Add_CheckedChanged($onLayoutAndPreview)
    $patBox.Add_SelectedIndexChanged($onLayoutAndPreview)
    $updScope.Add_SelectedIndexChanged($onLayoutAndPreview)
    $rndCharset.Add_SelectedIndexChanged($onLayoutAndPreview)
    $lstOrder.Add_SelectedIndexChanged($onLayoutAndPreview)
    $rngOrder.Add_SelectedIndexChanged($onLayoutAndPreview)

    foreach ($cb in @($colBox, $addPos, $updCond, $lstSep)) { $cb.Add_SelectedIndexChanged($onPreview) }
    foreach ($ck in @($rndUnique, $lstKeepEmpty)) { $ck.Add_CheckedChanged($onPreview) }
    foreach ($tb in @($seqPrefix, $seqSuffix, $rndCustom, $rndPrefix, $rndSuffix, $rndSeed, $lstText, $lstSeed, $rngSeed, $rngPrefix, $rngSuffix, $fixValue)) {
        $tb.Add_TextChanged($onPreview)
    }
    foreach ($nb in @($addCount, $rowStart, $rowEnd, $seqStart, $seqStep, $seqPad, $seqRepeat, $rndMax, $lstRepeat, $rngStart, $rngEnd, $rngStep, $rngPad, $rngRepeat)) {
        $nb.Add_ValueChanged($onPreview)
        $nb.Add_TextChanged($onPreview)
    }
    $rndMin.Add_ValueChanged({
            $frm = $this.FindForm()
            if ($null -eq $frm -or $null -eq $frm.Tag -or $frm.Tag.Loading) { return }
            if ($this.Value -gt $frm.Tag.RndMax.Value) { $frm.Tag.RndMax.Value = $this.Value }
            $frm.Tag.AppliedNote.Visible = $false
            Update-FillDialogPreview $frm
        })
    $rndMin.Add_TextChanged($onPreview)

    $linkLast.Add_LinkClicked({
            $frm = $this.FindForm()
            $la = $script:App.LastAddedRange
            if ($null -eq $frm -or $null -eq $la) { return }
            $s = $frm.Tag
            $s.Loading = $true
            try {
                $s.RbUpd.Checked = $true
                $s.UpdScope.SelectedIndex = 3
                $maxR = [Math]::Max(1, $script:App.Doc.DataCount)
                $s.RowStart.Value = [Math]::Min($maxR, [Math]::Max(1, [int]$la.StartRow1))
                $s.RowEnd.Value = [Math]::Min($maxR, [Math]::Max(1, [int]$la.EndRow1))
                if ($s.ColBox.Items.Count -gt 1) { $s.ColBox.SelectedIndex = (($s.ColBox.SelectedIndex + 1) % $s.ColBox.Items.Count) }
            } finally { $s.Loading = $false }
            $s.AppliedNote.Visible = $false
            Update-FillDialogLayout $frm
            Update-FillDialogPreview $frm
        })

    $f.Add_Shown({
            $s = $this.Tag
            [JmCsvEditor.Native]::Cue($s.SeqPrefix, '例: USER_')
            [JmCsvEditor.Native]::Cue($s.SeqSuffix, '例: @example.com')
            [JmCsvEditor.Native]::Cue($s.RndCustom, '例: ABCDEF012345')
            [JmCsvEditor.Native]::Cue($s.RndPrefix, '例: TK_')
            [JmCsvEditor.Native]::Cue($s.RndSuffix, '任意')
            [JmCsvEditor.Native]::Cue($s.RndSeed, '任意（再現用）')
            [JmCsvEditor.Native]::Cue($s.LstSeed, '任意（再現用）')
            [JmCsvEditor.Native]::Cue($s.RngSeed, '任意（再現用）')
            [JmCsvEditor.Native]::Cue($s.RngPrefix, '例: ITEM_')
            [JmCsvEditor.Native]::Cue($s.RngSuffix, '任意')
            [JmCsvEditor.Native]::Cue($s.FixValue, '空欄で対象セルを空白に設定')
        })

    $st.Loading = $false
    Update-FillDialogLayout $f
    Update-FillDialogPreview $f
    return $f
}
function Show-FillDialog([string]$InitialMode = 'add', [int]$InitialCol = -1) {
    $f = New-FillDialog $InitialMode $InitialCol
    [void]$f.ShowDialog((Get-Owner))
    $f.Dispose()
}
function Invoke-OpenFillDialog([string]$mode = 'add', [int]$col = -1) {
    $App = $script:App
    if ($null -eq $App.Doc) { Set-Message '先にファイルを開くか新規作成してください'; return }
    if ($App.Doc.ReadOnly) { Set-Message '読み取り専用です（編集するには読み取り専用を解除してください）'; return }
    Complete-Edits
    Show-FillDialog $mode $col
}

# ----------------------------------------------------------------------------- 画面: フォルダ内 CSV データ分布分析（Excel 出力）
function Update-AnalyzeDialogPreview($f) {
    $st = $f.Tag
    if ($st.Loading) { return }
    $T = [JmCsvEditor.Theme]
    $dir = $st.DirBox.Text.Trim().Trim('"')
    if (-not $dir) {
        $st.InfoLabel.ForeColor = $T::Muted
        $st.InfoLabel.Text = '分析対象のフォルダを指定してください。'
        $st.RunBtn.Enabled = $false
        return
    }
    if (-not (Test-Path -LiteralPath $dir)) {
        $st.InfoLabel.ForeColor = $T::Warn
        $st.InfoLabel.Text = '指定されたフォルダが見つかりません。'
        $st.RunBtn.Enabled = $false
        return
    }
    $items = @(Get-AnalyzeFileList $dir ([bool]$st.ChkRec.Checked) ([bool]$st.ChkTsv.Checked))
    $st.FoundCount = $items.Count
    if ($items.Count -eq 0) {
        $extText = $(if ($st.ChkTsv.Checked) { 'CSV / TSV' } else { 'CSV' })
        $st.InfoLabel.ForeColor = $T::Warn
        $st.InfoLabel.Text = '対象の ' + $extText + ' ファイルが 0 件です。'
        $st.RunBtn.Enabled = $false
    } else {
        $totBytes = 0L
        foreach ($it in $items) { $totBytes += [long]$it.Length }
        $kb = [Math]::Round($totBytes / 1024.0, 1).ToString('#,##0.0', [System.Globalization.CultureInfo]::InvariantCulture)
        $st.InfoLabel.ForeColor = $T::Accent
        $st.InfoLabel.Text = '検出ファイル: ' + $items.Count.ToString('N0') + ' 件（合計 ' + $kb + ' KB）'
        $st.RunBtn.Enabled = $true
    }
    if (-not $st.OutTouched -and $items.Count -gt 0) {
        $st.Loading = $true
        try { $st.OutBox.Text = Get-DefaultAnalyzeOutPath $dir } finally { $st.Loading = $false }
    }
}
function Invoke-AnalyzeDialogExecute($f) {
    $st = $f.Tag
    $App = $script:App
    $dir = $st.DirBox.Text.Trim().Trim('"')
    $out = $st.OutBox.Text.Trim().Trim('"')
    if (-not $dir -or -not (Test-Path -LiteralPath $dir)) {
        [void](Show-Msg '分析対象のフォルダが存在しません。' 'OK' 'warn')
        return $false
    }
    $rec = [bool]$st.ChkRec.Checked
    $incTsv = [bool]$st.ChkTsv.Checked
    $topNVal = Get-NumInt $st.NumTopN
    $maxShVal = Get-NumInt $st.NumMaxSh
    $openAfter = [bool]$st.ChkOpen.Checked
    $items = @(Get-AnalyzeFileList $dir $rec $incTsv)
    if ($items.Count -eq 0) {
        [void](Show-Msg '分析対象のファイルが見つかりません。' 'OK' 'warn')
        return $false
    }
    if (-not $out) { $out = Get-DefaultAnalyzeOutPath $dir }
    $outFull = Resolve-UserPath $out
    if (-not $outFull.EndsWith('.xlsx', [StringComparison]::OrdinalIgnoreCase)) { $outFull += '.xlsx' }

    $usedJmx = New-Object System.Collections.Generic.List[string]
    try { $targets = New-AnalyzeTargets $items $false '' '' $usedJmx }
    catch { [void](Show-Msg ('分析の準備に失敗しました。' + "`r`n`r`n" + $_.Exception.Message) 'OK' 'error'); return $false }

    $inItems = New-Object System.Collections.Generic.List[object]
    foreach ($fi in $items) { $inItems.Add(@{ Label = '分析対象ファイル'; Path = [string]$fi.FullName }) }
    foreach ($jp in $usedJmx) { $inItems.Add(@{ Label = '参照 JMX'; Path = $jp }) }
    $colErr = Find-OutputPathCollision $inItems @(@{ Label = '出力 Excel'; Path = $outFull })
    if ($colErr) {
        [void](Show-Msg $colErr 'OK' 'error')
        return $false
    }

    $opt = New-Object JmCsvEditor.AnalyzeOptions
    $opt.TargetDir = [IO.Path]::GetFullPath($dir)
    $opt.Recursive = $rec
    $opt.IncludeTsv = $incTsv
    $opt.TopN = $topNVal
    $opt.MaxDetailSheets = $maxShVal
    $opt.OutPath = $outFull
    $opt.ToolVersion = $script:ToolVersion

    $job = New-Object JmCsvEditor.AnalyzeJob
    $job.Targets = $targets
    $job.Options = $opt
    $w = Wait-BackgroundJob $job 'CSV データ分布を分析中'
    if ($w.Cancelled) { Set-Message 'CSV データ分布分析を中止しました'; return $false }
    if ($job.Error) { [void](Show-Msg ('分析または Excel 出力に失敗しました。' + "`r`n`r`n" + $job.Error) 'OK' 'error'); return $false }

    $App.Conf.Analyze = [ordered]@{ Dir = $dir; Recursive = $rec; IncludeTsv = $incTsv; TopN = $topNVal; MaxSheets = $maxShVal; OpenAfter = $openAfter }
    $fd = $job.Result
    $st.LastOutPath = $outFull
    $st.LastResult = $fd
    Set-Message ('CSV データ分布分析を Excel に出力しました（' + $fd.TotalFiles.ToString('N0') + ' ファイル・' + $fd.TotalDataRows.ToString('N0') + ' 行）')
    $msg = "CSV データ分布の分析結果を Excel に出力しました。`r`n`r`n" +
        '出力ファイル: ' + $outFull + "`r`n" +
        '対象ファイル: ' + $fd.TotalFiles.ToString('N0') + ' 件（総データ行 ' + $fd.TotalDataRows.ToString('N0') + ' 行・総列数 ' + $fd.TotalCols.ToString('N0') + " 列）`r`n" +
        '全体空白率  : ' + ($fd.OverallEmptyRate * 100.0).ToString('0.00', [System.Globalization.CultureInfo]::InvariantCulture) + "%`r`n" +
        '検出事項    : 警告 ' + $fd.WarnAlertCount.ToString('N0') + ' 件・注意 ' + $fd.CautionAlertCount.ToString('N0') + ' 件'
    [void](Show-Msg $msg 'OK' $(if ($fd.WarnAlertCount -gt 0) { 'warn' } else { 'info' }) 'CSV データ分布分析の完了')
    if ($openAfter -and (Test-Path -LiteralPath $outFull -PathType Leaf)) {
        try { Start-Process -FilePath $outFull } catch { }
    }
    return $true
}
function Update-AnalyzeDialogLayout($f) {
    if ($null -eq $f -or $f.IsDisposed -or $null -eq $f.Tag) { return }
    $st = $f.Tag
    $root = $st.Root
    $btns = $st.Btns
    if ($null -eq $root) { return }
    $w = $f.ClientSize.Width
    if ($w -le 0) { $w = S 680 }
    if ($st.HeaderLabel) {
        $hdrPadH = $(if ($st.HeaderPanel) { $st.HeaderPanel.Padding.Horizontal } else { S 20 })
        $maxLblW = [Math]::Max((S 320), $w - $root.Padding.Horizontal - $hdrPadH - (S 4))
        if ($st.HeaderLabel.MaximumSize.Width -ne $maxLblW) {
            $st.HeaderLabel.MaximumSize = New-Object System.Drawing.Size($maxLblW, 0)
        }
    }
    $f.PerformLayout()
    $root.PerformLayout()
    $pref = $root.GetPreferredSize((New-Object System.Drawing.Size($w, 0)))
    $needH = $pref.Height + (S 12)
    if ($btns) {
        $overflow = ($btns.Bottom + $root.Padding.Bottom) - $f.ClientSize.Height
        if ($overflow -gt 0) {
            $needH = [Math]::Max($needH, $f.ClientSize.Height + $overflow + (S 4))
        }
    }
    $targetH = [Math]::Max((S 420), $needH)
    $maxClientH = 0
    try {
        $wa = [System.Windows.Forms.Screen]::FromControl($f).WorkingArea
        $chromeH = $f.Height - $f.ClientSize.Height
        if ($chromeH -lt (S 32)) { $chromeH = S 40 }
        $maxClientH = $wa.Height - $chromeH - (S 40)
        if ($maxClientH -gt (S 240) -and $targetH -gt $maxClientH) {
            $targetH = $maxClientH
            $root.AutoScroll = $true
        }
    } catch { }
    if ($targetH -gt $f.ClientSize.Height) {
        $f.ClientSize = New-Object System.Drawing.Size($w, $targetH)
        $f.PerformLayout()
        $root.PerformLayout()
        if ($btns -and -not $root.AutoScroll) {
            $overflow2 = ($btns.Bottom + $root.Padding.Bottom) - $f.ClientSize.Height
            if ($overflow2 -gt 0) {
                $targetH2 = $f.ClientSize.Height + $overflow2 + (S 4)
                if ($maxClientH -gt (S 240) -and $targetH2 -gt $maxClientH) {
                    $targetH2 = $maxClientH
                    $root.AutoScroll = $true
                }
                if ($targetH2 -gt $f.ClientSize.Height) {
                    $f.ClientSize = New-Object System.Drawing.Size($w, $targetH2)
                    $f.PerformLayout()
                    $root.PerformLayout()
                }
            }
        }
    }
}
function New-AnalyzeDialog([string]$InitialDir = '') {
    $App = $script:App
    $T = [JmCsvEditor.Theme]
    $f = New-Dialog 'フォルダ内 CSV データ分布分析（Excel 出力）' (S 680) (S 420)
    $st = @{ Loading = $true; OutTouched = $false; FoundCount = 0; LastOutPath = ''; LastResult = $null }
    $f.Tag = $st

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = 'Fill'
    $root.Padding = New-Object System.Windows.Forms.Padding((S 16), (S 12), (S 16), (S 14))
    $root.ColumnCount = 1
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    $root.RowCount = 7
    for ($i = 0; $i -lt 5; $i++) { [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize'))) }
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))

    # 説明ヘッダ
    $hdr = New-Object System.Windows.Forms.TableLayoutPanel
    $hdr.Dock = 'Top'
    $hdr.AutoSize = $true
    $hdr.AutoSizeMode = 'GrowAndShrink'
    $hdr.ColumnCount = 1
    $hdr.RowCount = 1
    [void]$hdr.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    [void]$hdr.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    $hdr.BackColor = $T::Panel
    $hdr.Padding = New-Object System.Windows.Forms.Padding((S 10), (S 8), (S 10), (S 8))
    $hdr.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, (S 10))
    $hLbl = New-Label '指定フォルダ配下の CSV について、欠損・一意性・最頻値・均等度・文字長・数値分布・JMeter 整合性を分析し、モノトーン基調（Meiryo UI）の Excel (.xlsx) に出力します。'
    $hLbl.MaximumSize = New-Object System.Drawing.Size((S 620), 0)
    $hLbl.Margin = New-Object System.Windows.Forms.Padding(0)
    $hdr.Controls.Add($hLbl, 0, 0)
    $root.Controls.Add($hdr, 0, 0)

    # 対象フォルダ
    $pDir = New-Object System.Windows.Forms.TableLayoutPanel
    $pDir.Dock = 'Top'; $pDir.AutoSize = $true; $pDir.AutoSizeMode = 'GrowAndShrink'
    $pDir.ColumnCount = 2; $pDir.RowCount = 4; $pDir.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, (S 6))
    [void]$pDir.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    [void]$pDir.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    for ($i = 0; $i -lt 4; $i++) { [void]$pDir.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize'))) }
    $lDir = New-Label '対象フォルダ（CSV が格納されているフォルダ）' 'bold'
    $lDir.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 2), (S 3), (S 3))
    $pDir.Controls.Add($lDir, 0, 0); $pDir.SetColumnSpan($lDir, 2)
    $tbDir = New-Object System.Windows.Forms.TextBox
    $tbDir.Anchor = ([System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $tbDir.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 6), (S 3))
    $btnDir = New-Button '参照…' -Glyph 0xE8B7
    $btnDir.Anchor = [System.Windows.Forms.AnchorStyles]::Left
    $pDir.Controls.Add($tbDir, 0, 1); $pDir.Controls.Add($btnDir, 1, 1)
    $optRow = New-Flow
    $optRow.Dock = 'Fill'
    $chkRec = New-Object System.Windows.Forms.CheckBox
    $chkRec.Text = 'サブフォルダも含めて検索する'; $chkRec.AutoSize = $true; $chkRec.Checked = $true
    $chkRec.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 4), (S 18), (S 2))
    $chkTsv = New-Object System.Windows.Forms.CheckBox
    $chkTsv.Text = 'TSV (*.tsv) も含める'; $chkTsv.AutoSize = $true; $chkTsv.Checked = $false
    $chkTsv.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 4), (S 12), (S 2))
    $optRow.Controls.AddRange(@($chkRec, $chkTsv))
    $pDir.Controls.Add($optRow, 0, 2); $pDir.SetColumnSpan($optRow, 2)
    $infoLbl = New-Label '' 'muted'
    $infoLbl.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 2), (S 3), (S 2))
    $pDir.Controls.Add($infoLbl, 0, 3); $pDir.SetColumnSpan($infoLbl, 2)
    $root.Controls.Add($pDir, 0, 1)

    # 出力先 Excel
    $pOut = New-Object System.Windows.Forms.TableLayoutPanel
    $pOut.Dock = 'Top'; $pOut.AutoSize = $true; $pOut.AutoSizeMode = 'GrowAndShrink'
    $pOut.ColumnCount = 2; $pOut.RowCount = 2; $pOut.Margin = New-Object System.Windows.Forms.Padding(0, (S 4), 0, (S 8))
    [void]$pOut.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    [void]$pOut.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    for ($i = 0; $i -lt 2; $i++) { [void]$pOut.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize'))) }
    $lOut = New-Label '出力 Excel ファイル (.xlsx)' 'bold'
    $lOut.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 2), (S 3), (S 3))
    $pOut.Controls.Add($lOut, 0, 0); $pOut.SetColumnSpan($lOut, 2)
    $tbOut = New-Object System.Windows.Forms.TextBox
    $tbOut.Anchor = ([System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $tbOut.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 6), (S 3))
    $btnOut = New-Button '保存先…' -Glyph 0xE792
    $btnOut.Anchor = [System.Windows.Forms.AnchorStyles]::Left
    $pOut.Controls.Add($tbOut, 0, 1); $pOut.Controls.Add($btnOut, 1, 1)
    $root.Controls.Add($pOut, 0, 2)

    # 分析オプション
    $pNum = New-Flow
    $pNum.Dock = 'Top'
    $pNum.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, (S 4))
    $pNum.Controls.Add((New-Label '頻度上位表示件数 (Top N)'))
    $numTopN = New-NumBox 1 100 10 72
    $pNum.Controls.Add($numTopN)
    $lMaxSh = New-Label '個別詳細シート上限'
    $lMaxSh.Margin = New-Object System.Windows.Forms.Padding((S 10), (S 7), (S 3), (S 3))
    $pNum.Controls.Add($lMaxSh)
    $numMaxSh = New-NumBox 0 200 30 72
    $pNum.Controls.Add($numMaxSh)
    $root.Controls.Add($pNum, 0, 3)

    $chkOpen = New-Object System.Windows.Forms.CheckBox
    $chkOpen.Text = '出力後に Excel ファイルを開く'; $chkOpen.AutoSize = $true; $chkOpen.Checked = $true
    $chkOpen.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 2), (S 3), (S 6))
    $root.Controls.Add($chkOpen, 0, 4)

    # ボタン行（Row 5 の Percent 100 スペーサーの下、Row 6 の AutoSize 行に固定）
    $btns = New-Flow 'RightToLeft'
    $btns.Dock = 'Fill'
    $btns.WrapContents = $false
    $btns.Margin = New-Object System.Windows.Forms.Padding(0, (S 10), 0, 0)
    $btnClose = New-Button '閉じる'
    $btnClose.MinimumSize = New-Object System.Drawing.Size((S 96), (S 32))
    $btnClose.DialogResult = 'Cancel'
    $btnRun = New-Button '分析して Excel 出力' -Primary -Glyph 0xE9D2
    $btnRun.MinimumSize = New-Object System.Drawing.Size((S 176), (S 32))
    $btns.Controls.Add($btnClose); $btns.Controls.Add($btnRun)
    $root.Controls.Add($btns, 0, 6)
    $f.Controls.Add($root)
    $f.AcceptButton = $btnRun
    $f.CancelButton = $btnClose

    $st.DirBox = $tbDir; $st.OutBox = $tbOut; $st.ChkRec = $chkRec; $st.ChkTsv = $chkTsv
    $st.NumTopN = $numTopN; $st.NumMaxSh = $numMaxSh; $st.ChkOpen = $chkOpen
    $st.InfoLabel = $infoLbl; $st.RunBtn = $btnRun; $st.CloseBtn = $btnClose
    $st.Root = $root; $st.Btns = $btns; $st.HeaderPanel = $hdr; $st.HeaderLabel = $hLbl

    # 初期値の復元
    $saved = $App.Conf.Analyze
    $initDir = $InitialDir
    if (-not $initDir -and $App.Doc -and $App.Doc.Path) { $initDir = [IO.Path]::GetDirectoryName($App.Doc.Path) }
    if (-not $initDir -and $saved -and $saved.Dir -and (Test-Path -LiteralPath ([string]$saved.Dir))) { $initDir = [string]$saved.Dir }
    if (-not $initDir) { $initDir = (Get-Location).ProviderPath }
    $tbDir.Text = $initDir
    if ($saved) {
        if ($null -ne $saved.Recursive) { $chkRec.Checked = [bool]$saved.Recursive }
        if ($null -ne $saved.IncludeTsv) { $chkTsv.Checked = [bool]$saved.IncludeTsv }
        if ($null -ne $saved.TopN) { $numTopN.Value = [Math]::Max(1, [Math]::Min(100, [int]$saved.TopN)) }
        if ($null -ne $saved.MaxSheets) { $numMaxSh.Value = [Math]::Max(0, [Math]::Min(200, [int]$saved.MaxSheets)) }
        if ($null -ne $saved.OpenAfter) { $chkOpen.Checked = [bool]$saved.OpenAfter }
    }
    $tbOut.Text = Get-DefaultAnalyzeOutPath $initDir

    # イベント連携
    $btnDir.Add_Click({
            $frm = $this.FindForm()
            $s = $frm.Tag
            $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
            $dlg.Description = 'データ分布を分析する CSV フォルダを選択してください'
            $cur = $s.DirBox.Text.Trim().Trim('"')
            if ($cur -and (Test-Path -LiteralPath $cur -PathType Container)) { $dlg.SelectedPath = $cur }
            if ($dlg.ShowDialog($frm) -eq 'OK') {
                $s.OutTouched = $false
                $s.DirBox.Text = $dlg.SelectedPath
                Update-AnalyzeDialogPreview $frm
            }
            $dlg.Dispose()
        })
    $btnOut.Add_Click({
            $frm = $this.FindForm()
            $s = $frm.Tag
            $dlg = New-Object System.Windows.Forms.SaveFileDialog
            $dlg.Title = '分析結果 Excel ファイルの保存先'
            $dlg.Filter = 'Excel ブック (*.xlsx)|*.xlsx|すべてのファイル (*.*)|*.*'
            $dlg.DefaultExt = 'xlsx'
            $cur = $s.OutBox.Text.Trim().Trim('"')
            if ($cur) {
                try {
                    $d = [IO.Path]::GetDirectoryName($cur)
                    if ($d -and (Test-Path -LiteralPath $d)) { $dlg.InitialDirectory = $d }
                    $dlg.FileName = [IO.Path]::GetFileName($cur)
                } catch { }
            }
            if ($dlg.ShowDialog($frm) -eq 'OK') {
                $s.OutTouched = $true
                $s.Loading = $true
                try { $s.OutBox.Text = $dlg.FileName } finally { $s.Loading = $false }
            }
            $dlg.Dispose()
        })
    $tbDir.Add_TextChanged({ $frm = $this.FindForm(); if ($frm -and -not $frm.Tag.Loading) { $frm.Tag.OutTouched = $false; Update-AnalyzeDialogPreview $frm } })
    $tbOut.Add_TextChanged({ $frm = $this.FindForm(); if ($frm -and -not $frm.Tag.Loading) { $frm.Tag.OutTouched = $true } })
    $chkRec.Add_CheckedChanged({ $frm = $this.FindForm(); if ($frm) { Update-AnalyzeDialogPreview $frm } })
    $chkTsv.Add_CheckedChanged({ $frm = $this.FindForm(); if ($frm) { Update-AnalyzeDialogPreview $frm } })
    $btnRun.Add_Click({
            $frm = $this.FindForm()
            if (Invoke-AnalyzeDialogExecute $frm) { $frm.DialogResult = 'OK'; $frm.Close() }
        })
    $f.Add_Load({ Update-AnalyzeDialogLayout $this })

    $st.Loading = $false
    Update-AnalyzeDialogPreview $f
    Update-AnalyzeDialogLayout $f
    return $f
}
function Invoke-OpenAnalyzeDialog {
    $dlg = New-AnalyzeDialog
    try { [void]$dlg.ShowDialog((Get-Owner)) }
    finally { $dlg.Dispose() }
}

function Show-Help {
    $f = New-Dialog '使い方' (S 780) (S 640) -Sizable
    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Multiline = $true
    $tb.ReadOnly = $true
    $tb.ScrollBars = 'Vertical'
    $tb.Dock = 'Fill'
    $tb.BorderStyle = 'None'
    $tb.BackColor = [JmCsvEditor.Theme]::Back
    $tb.Font = $script:App.Font
    $tb.Text = @"
$($script:ToolName) v$($script:ToolVersion)

■ 何をするアプリか
JMeter の CSV Data Set Config が読み込む CSV / TSV のテストデータを、安全に編集します。
保存の前に、JMeter 5.6.3 と同じ規則でファイルを読み直し、指定した変数に意図どおり値が設定されるかを確かめます。

■ 画面
・上の「JMeter の読み込み設定」: このファイルを読む CSV Data Set の設定です。ファイルを開くと、
  ファイルのフォルダとその 2 つ上までの JMX から自動で探します（見つからない場合は拡張子から推定:
  .tsv = タブ区切り・引用符なし、.csv = カンマ区切り・引用符あり）。ここで変えても JMX は変わりません。
・左の一覧: 列の見出しは「列番号」と「JMeter が使う変数名」です。
  - 斜線のセル: その行に列がない（JMeter は前の行の値のままにします）
  - 左上に三角のあるセル・薄いネイビーのセル: 変更した値（行番号の左の線は変更した行）
  - バーガンディの行番号（!）: JMeter が正しく読めない行（空行・列の数の違い・引用符の誤りなど）
  - 改行は ↵、タブは → で表示します
・右の「行の詳細」: 選んだ行の列ごとの 変数名・値・状態 を表示します。値の欄を直接編集するか、
  下の編集欄で編集して［反映］（Ctrl+Enter）を押します。改行・タブを含む値・長い値は編集欄で編集します。

■ 行の自動追加 / 列の一括更新（Ctrl+Shift+A / Ctrl+Shift+U）
・行を自動追加: 指定した行数分を自動追加します。指定した列に値を生成し、それ以外の列はすべて空白で設定します。
・列を一括更新: 既存行（全データ行 / 絞り込み表示中 / 選択中 / 行番号の範囲）の指定列だけを一括更新します
  （すべて上書き / 空白セルのみ設定 / 値があるセルのみ上書きを選択可能。他の列は変更しません）。
・対応パターン（追加・更新ともに共通）:
  - 連番（開始値・増分・ゼロ埋め桁数・各値の連続回数）
  - 固定文字列 + 連番（接頭辞 + 連番 + 接尾辞）
  - ランダム文字列（英数字 / 英字 / 数字 / 16進数 / UUID / カスタム文字種・最小/最大文字数・重複なし・シード）
  - 指定した複数文字列の繰り返し（改行 / カンマ / タブ区切り・先頭に戻る / 往復 / ランダム・連続回数）
  - 指定した範囲数値内での繰り返し（開始～終了・ステップ・ゼロ埋め・接頭辞/接尾辞・先頭に戻る / 往復 / ランダム）
  - 固定文字列（すべて同じ値、または空欄で対象セルを一括クリア）
・［適用（続けて設定）］を使うと、ダイアログを閉じずに追加した行の別列へ続けて値を設定できます。
・実行後も Ctrl+Z で 1 回で元に戻せます。

■ 保存（Ctrl+S）
・保存の前に JMeter での読み込みを確認し、問題があれば修正案を示します（修正案は Ctrl+Z で戻せます）。
・変更していない行は 1 文字も変えずに書き出します。文字コード・改行は、元のファイルと同じです
  （ステータスバーの文字コード・改行をクリックすると変更できます）。
・保存のたびに、保存前のファイルをバックアップします（ファイル → バックアップのフォルダを開く）。
・一時ファイルに書いてから置き換えるため、途中で失敗しても元のファイルは壊れません。
・Excel などで開いているファイルは保存できません。閉じてから保存してください。

■ キー操作
  Ctrl+O 開く / Ctrl+S 保存 / Ctrl+Shift+S 名前を付けて保存 / F5 JMeter 読み込みチェック
  Ctrl+Z 元に戻す / Ctrl+Y・Ctrl+Shift+Z やり直し / Ctrl+C コピー / Ctrl+X 切り取り / Ctrl+V 貼り付け（Excel から可）
  Delete 値を消去 / F2 セルを編集 / Ctrl+Enter 詳細の編集欄で編集（編集欄では反映）/ Esc 編集欄の変更を取り消す
  Ctrl+I 下に行を挿入 / Ctrl+Shift+I 上に行を挿入 / Ctrl+D 行を複製 / Ctrl+- 行を削除 / Alt+↑↓ 行を移動
  Ctrl+Shift+A 行を自動追加 / Ctrl+Shift+U 列を一括更新
  Ctrl+F 検索 / Ctrl+H 置換 / F3・Shift+F3 次・前を検索 / Ctrl+G 行へ移動 / Ctrl+E 絞り込み
  Ctrl+PageUp・Ctrl+PageDown 前の行・次の行（詳細）

■ JMeter の読み方（主なもの）
・1 行目を変数名にする設定（変数名が空欄）では、1 行目を読んで変数名にします（前後の空白は除きます）。
・空行も 1 回分として読みます（引用符なし: すべての変数が <EOF>、引用符あり: 1 列目が空、ほかは前の値のまま）。
・列が足りない行は、足りない列の変数が前の行の値のまま、多い列は読まれません。
・引用符を解釈する設定では、"…" の中の区切り文字・改行も値になります。"" は " 1 文字です。
  引用符の誤りがある行は読めず（<EOF>）、残りの部分が次の 1 回分として読まれます。
・引用符を解釈しない設定（.tsv）では、値の中の区切り文字・改行で列や行が分かれます。
・UTF-8 の BOM は除いて読みます。CSV Data Set の文字コードと違う文字コードのファイルは文字化けします。

■ フォルダ内 CSV データ分布分析（Excel 出力 / Ctrl+Shift+D）
・指定したフォルダ配下（サブフォルダ含む）の CSV ファイルを一括で読み込み、ファイル別・列別のデータ分布を
  モノトーン基調（Meiryo UI・#333333・アクセント #1A2B4C・警告/注意 #800020）の Excel (.xlsx) に出力します。
・分析内容: 欠損（空白率・列欠損）・完全重複行・推定データ型・ユニーク率・最頻値（Top1/Top3占有率）・
  均等度（正規化エントロピー）・文字長（最小/平均/最大）・出現頻度 Top N・数値統計（四分位/パーセンタイル/
  標準偏差/ヒストグラム）・JMeter 読み込み整合性チェック。
・Excel 不要（OpenXML を直接生成）で、サマリー・列別分布一覧・頻度分布・数値分布・個別 CSV 詳細シートと
  分布グラフを自動生成します。

■ コマンドでの実行（バッチ・自動化向け）
  jmeter_csv_editor.bat -Check <ファイル> [-Jmx <JMX>] [-ReportJson <JSON>]
    終了コード: 0 = 問題なし / 1 = 警告あり / 2 = エラーあり / 3 = 読み込めない
  jmeter_csv_editor.bat -Analyze <フォルダ> [-OutPath <XLSX>] [-NoRecurse] [-IncludeTsv] [-TopN 10] [-MaxSheets 30]
  jmeter_csv_editor.bat -AutoAdd <ファイル> -Column <列> -Pattern <種別> -Count <行数> [オプション]
  jmeter_csv_editor.bat -UpdateColumn <ファイル> -Column <列> -Pattern <種別> [オプション]
"@
    $f.Controls.Add($tb)
    $f.Padding = New-Object System.Windows.Forms.Padding((S 16))
    $f.Add_Shown({ $t = $this.Controls[0]; $t.SelectionStart = 0; $t.SelectionLength = 0 })
    [void]$f.ShowDialog((Get-Owner))
    $f.Dispose()
}

# ----------------------------------------------------------------------------- 画面: 組み立て
function Add-MenuItem($parent, [string]$text, [scriptblock]$action, [string]$keys = '', [string]$keyText = '', [int]$glyph = 0) {
    $mi = New-Object System.Windows.Forms.ToolStripMenuItem($text)
    $mi.ForeColor = [JmCsvEditor.Theme]::Text
    if ($keys) { $mi.ShortcutKeys = [System.Windows.Forms.Keys]$keys }
    if ($keyText) { $mi.ShortcutKeyDisplayString = $keyText }
    if ($glyph) { $mi.Image = New-Glyph $glyph ([JmCsvEditor.Theme]::Accent) (S 16) }
    if ($action) { $mi.Add_Click($action) }
    [void]$parent.DropDownItems.Add($mi)
    return $mi
}
function Add-Sep($parent) { [void]$parent.DropDownItems.Add((New-Object System.Windows.Forms.ToolStripSeparator)) }
function Add-Tool($strip, [string]$text, [int]$glyph, [string]$tip, [scriptblock]$action, [switch]$ShowText) {
    $b = New-Object System.Windows.Forms.ToolStripButton
    $b.Text = $text
    $b.ToolTipText = $tip
    $b.ForeColor = [JmCsvEditor.Theme]::Text
    $b.Image = New-Glyph $glyph ([JmCsvEditor.Theme]::Accent) (S 18)
    $b.DisplayStyle = $(if ($ShowText) { 'ImageAndText' } else { 'Image' })
    $b.Padding = New-Object System.Windows.Forms.Padding((S 3), (S 2), (S 3), (S 2))
    $b.Add_Click($action)
    [void]$strip.Items.Add($b)
    return $b
}
function Invoke-GridCommand([string]$cmd) {
    # 一覧・詳細・編集欄のどこにフォーカスがあっても使えるコマンド（文字の欄では、その欄の操作）
    $App = $script:App
    $g = $App.Grid
    $ac = $App.Form.ActiveControl
    while ($ac -is [System.Windows.Forms.ContainerControl] -and $ac.ActiveControl) { $ac = $ac.ActiveControl }
    $tb = $ac -as [System.Windows.Forms.TextBoxBase]
    if ($tb -and $cmd -in @('copy', 'cut', 'paste', 'undo', 'selectall')) {
        switch ($cmd) { 'copy' { $tb.Copy() } 'cut' { $tb.Cut() } 'paste' { $tb.Paste() } 'undo' { $tb.Undo() } 'selectall' { $tb.SelectAll() } }
        return
    }
    if ($null -eq $App.Doc) { return }
    Complete-Edits
    switch ($cmd) {
        'undo' { $g.UndoAction() }
        'redo' { $g.RedoAction() }
        'copy' { $g.CopySelection($false) }
        'cut' { $g.CopySelection($true) }
        'paste' { $g.PasteClipboard() }
        'clear' { $g.ClearSelectedValues() }
        'selectall' { $g.SelectAll() }
        'insertBelow' { $g.InsertRows($true, $false) }
        'insertAbove' { $g.InsertRows($false, $false) }
        'duplicate' { $g.InsertRows($true, $true) }
        'delete' { $g.DeleteSelectedRows() }
        'up' { $g.MoveSelectedRows(-1) }
        'down' { $g.MoveSelectedRows(1) }
    }
    Update-Title
}
function Invoke-ApplyFilter {
    $App = $script:App
    $g = $App.Grid
    if ($null -eq $App.Doc) { return }
    Complete-Edits
    $c = $App.Ctl
    $prevRec = $g.ActiveRec
    $prevCol = $g.CurrentCol
    $g.FilterText = $c.FilterText.Text
    $g.FilterCol = $c.FilterCol.SelectedIndex - 1
    $g.FilterChanged = $c.FilterChanged.Checked
    $g.FilterProblems = $c.FilterProblems.Checked
    $g.FilterCase = $false
    $g.Pinned.Clear()
    $App.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    $App.Syncing = $true
    try {
        $g.ApplyFilter()
        $c.FilterClear.Enabled = $g.IsFiltered
        $g.ClearSelection()
        if ($g.RowCount -gt 0) {
            $targetRec = $(if ($prevRec -ge 0 -and $g.RowOf($prevRec) -ge 0) { $prevRec } else { $g.RecAt(0) })
            [void]$g.GoTo($targetRec, $prevCol)
        }
    } finally {
        $App.Syncing = $false
        $App.Form.Cursor = [System.Windows.Forms.Cursors]::Default
    }
    Sync-DetailFromGrid -Force
    Update-Status
}
function Clear-Filter {
    $App = $script:App
    $c = $App.Ctl
    if ($App.FilterTimer) { $App.FilterTimer.Stop() }
    $App.Syncing = $true
    try {
        $c.FilterText.Text = ''
        $c.FilterChanged.Checked = $false
        $c.FilterProblems.Checked = $false
        $c.FilterCol.SelectedIndex = 0
    } finally { $App.Syncing = $false }
    if ($App.FilterTimer) { $App.FilterTimer.Stop() }
    Invoke-ApplyFilter
}
function Move-DetailRow([int]$delta) {
    $App = $script:App
    $d = $App.Doc
    $g = $App.Grid
    if ($null -eq $d -or $g.RowCount -eq 0) { return }
    Complete-Edits
    $row = 0
    if ($App.DetailRec -ge 0 -and $App.DetailRec -lt $d.HeaderOffset) {
        if ($delta -le 0) { return }
        $row = 0
    } else {
        $curRow = -1
        if ($App.DetailRec -ge $d.HeaderOffset) { $curRow = $g.RowOf($App.DetailRec) }
        if ($curRow -lt 0) { $curRow = $g.ActiveRowIndex }
        if ($curRow -lt 0) { $curRow = 0 }
        $row = [Math]::Max(0, [Math]::Min($g.RowCount - 1, $curRow + $delta))
    }
    $field = $App.Fields.CurrentField
    $col = $(if ($field -ge 0) { $field } else { $g.CurrentCol })
    $keepRowSel = ($g.SelectedRowCount -eq 1)
    $App.Syncing = $true
    try {
        $g.ClearSelection()
        [void]$g.GoTo($g.RecAt($row), $col)
        if ($keepRowSel -and $row -lt $g.RowCount) { $g.Rows[$row].Selected = $true }
    } finally { $App.Syncing = $false }
    Sync-DetailFromGrid -Force
}

function New-MainForm {
    $App = $script:App
    $T = [JmCsvEditor.Theme]
    $form = New-Object System.Windows.Forms.Form
    $App.Form = $form
    $form.Text = $script:ToolName
    $form.Font = $App.Font
    $form.BackColor = $T::Back
    $form.ForeColor = $T::Text
    $form.AutoScaleMode = 'None'
    $form.KeyPreview = $true
    $form.AllowDrop = $true
    $form.StartPosition = 'CenterScreen'
    $form.Size = New-Object System.Drawing.Size((S 1360), (S 860))
    $form.MinimumSize = New-Object System.Drawing.Size((S 900), (S 560))
    $App.Icon = $null
    try { $bmp = New-Glyph 0xE80A ($T::Accent) 32; if ($bmp) { $App.Icon = [System.Drawing.Icon]::FromHandle($bmp.GetHicon()); $form.Icon = $App.Icon } } catch { }
    $w = $App.Conf.Window
    if ($w -and $w.W -gt 400 -and $w.H -gt 300) {
        $rect = New-Object System.Drawing.Rectangle([int]$w.X, [int]$w.Y, [int]$w.W, [int]$w.H)
        $vis = $false
        foreach ($scr in [System.Windows.Forms.Screen]::AllScreens) { if ($scr.WorkingArea.IntersectsWith($rect)) { $vis = $true } }
        if ($vis) { $form.StartPosition = 'Manual'; $form.Bounds = $rect; if ($w.Max) { $form.WindowState = 'Maximized' } }
    }
    $App.ToolTip = New-Object System.Windows.Forms.ToolTip
    [System.Windows.Forms.ToolStripManager]::Renderer = New-Object System.Windows.Forms.ToolStripProfessionalRenderer((New-Object JmCsvEditor.MonoColors))
    $c = $App.Ctl

    # ---- メニュー
    $menu = New-Object System.Windows.Forms.MenuStrip
    $menu.Font = $App.Font
    $menu.BackColor = $T::Panel
    $menu.Padding = New-Object System.Windows.Forms.Padding((S 4), (S 2), 0, (S 2))
    $mFile = New-Object System.Windows.Forms.ToolStripMenuItem('ファイル(&F)')
    $mEdit = New-Object System.Windows.Forms.ToolStripMenuItem('編集(&E)')
    $mView = New-Object System.Windows.Forms.ToolStripMenuItem('表示(&V)')
    $mJm = New-Object System.Windows.Forms.ToolStripMenuItem('JMeter(&J)')
    $mHelp = New-Object System.Windows.Forms.ToolStripMenuItem('ヘルプ(&H)')
    foreach ($m in @($mFile, $mEdit, $mView, $mJm, $mHelp)) { $m.ForeColor = $T::Text; [void]$menu.Items.Add($m) }
    [void](Add-MenuItem $mFile '新規作成…' { New-CsvDocument } 'Control, N' '' 0xE710)
    [void](Add-MenuItem $mFile '開く…' { Invoke-OpenDialog } 'Control, O' '' 0xE8E5)
    $c.Recent = Add-MenuItem $mFile '最近使ったファイル' $null
    $c.Recent.DropDownItems.Add('（なし）') | Out-Null
    $c.Recent.Add_DropDownOpening({ Update-RecentMenu })
    [void](Add-MenuItem $mFile '読み直す' { $d = $script:App.Doc; if ($d -and $d.Path) { Open-CsvFile $d.Path } } 'Control, R' '' 0xE72C)
    Add-Sep $mFile
    [void](Add-MenuItem $mFile '上書き保存' { [void](Save-Document) } 'Control, S' '' 0xE74E)
    [void](Add-MenuItem $mFile '名前を付けて保存…' { [void](Save-Document -As) } 'Control, Shift, S' '' 0xE792)
    Add-Sep $mFile
    $c.MiBackup = Add-MenuItem $mFile '保存のたびにバックアップを作成する' { $a = $script:App; $a.Conf.Backup = -not $a.Conf.Backup; $this.Checked = $a.Conf.Backup }
    $c.MiBackup.Checked = [bool]$App.Conf.Backup
    [void](Add-MenuItem $mFile 'バックアップのフォルダを開く' {
            $d = $script:App.Doc
            $p = Join-Path $env:LOCALAPPDATA 'JMeterCsvEditor\backup'
            if ($d -and $d.Path) { $b = Get-BackupDir $d.Path; if (Test-Path -LiteralPath $b) { $p = $b } }
            if (-not (Test-Path -LiteralPath $p)) { [void](New-Item -ItemType Directory -Path $p -Force) }
            Start-Process explorer.exe -ArgumentList ('"' + $p + '"')
        } '' '' 0xE838)
    Add-Sep $mFile
    [void](Add-MenuItem $mFile '終了' { $script:App.Form.Close() } 'Alt, F4')

    $c.MiUndo = Add-MenuItem $mEdit '元に戻す' { Invoke-GridCommand 'undo' } '' 'Ctrl+Z' 0xE7A7
    $c.MiRedo = Add-MenuItem $mEdit 'やり直し' { Invoke-GridCommand 'redo' } '' 'Ctrl+Y' 0xE7A6
    Add-Sep $mEdit
    [void](Add-MenuItem $mEdit '切り取り' { Invoke-GridCommand 'cut' } '' 'Ctrl+X' 0xE8C6)
    [void](Add-MenuItem $mEdit 'コピー' { Invoke-GridCommand 'copy' } '' 'Ctrl+C' 0xE8C8)
    [void](Add-MenuItem $mEdit '貼り付け' { Invoke-GridCommand 'paste' } '' 'Ctrl+V' 0xE77F)
    [void](Add-MenuItem $mEdit '値を消去' { Invoke-GridCommand 'clear' } '' 'Delete' 0xE894)
    Add-Sep $mEdit
    [void](Add-MenuItem $mEdit '下に行を挿入' { Invoke-GridCommand 'insertBelow' } 'Control, I' '' 0xE710)
    [void](Add-MenuItem $mEdit '上に行を挿入' { Invoke-GridCommand 'insertAbove' } 'Control, Shift, I')
    [void](Add-MenuItem $mEdit '行を複製' { Invoke-GridCommand 'duplicate' } 'Control, D' '' 0xE8C8)
    [void](Add-MenuItem $mEdit '行を削除' { Invoke-GridCommand 'delete' } 'Control, OemMinus' 'Ctrl+-' 0xE74D)
    [void](Add-MenuItem $mEdit '行を上へ移動' { Invoke-GridCommand 'up' } 'Alt, Up' '' 0xE74A)
    [void](Add-MenuItem $mEdit '行を下へ移動' { Invoke-GridCommand 'down' } 'Alt, Down' '' 0xE74B)
    Add-Sep $mEdit
    [void](Add-MenuItem $mEdit '行を自動追加…' { Invoke-OpenFillDialog 'add' -1 } 'Control, Shift, A' '' 0xE8FD)
    [void](Add-MenuItem $mEdit '列を一括更新…' { Invoke-OpenFillDialog 'update' -1 } 'Control, Shift, U' '' 0xE70F)
    Add-Sep $mEdit
    [void](Add-MenuItem $mEdit '左に列を挿入…' { $script:App.MenuCol = -1; Invoke-InsertColumn $false })
    [void](Add-MenuItem $mEdit '右に列を挿入…' { $script:App.MenuCol = -1; Invoke-InsertColumn $true })
    [void](Add-MenuItem $mEdit '列名（変数名）を変更…' { $script:App.MenuCol = -1; Invoke-RenameColumn })
    [void](Add-MenuItem $mEdit '列を削除…' { $script:App.MenuCol = -1; Invoke-DeleteColumn })
    Add-Sep $mEdit
    [void](Add-MenuItem $mEdit '検索…' { Show-FindDialog } 'Control, F' '' 0xE721)
    [void](Add-MenuItem $mEdit '置換…' { Show-FindDialog -Replace } 'Control, H')
    [void](Add-MenuItem $mEdit '次を検索' { Invoke-FindAgain $true } 'F3')
    [void](Add-MenuItem $mEdit '前を検索' { Invoke-FindAgain $false } 'Shift, F3')
    [void](Add-MenuItem $mEdit '行へ移動…' { Show-GoToRow } 'Control, G')

    [void](Add-MenuItem $mView '絞り込み' { $f = $script:App.Ctl.FilterText; $f.Focus(); $f.SelectAll() } 'Control, E' '' 0xE71C)
    [void](Add-MenuItem $mView '絞り込みを解除' { Clear-Filter })
    Add-Sep $mView
    [void](Add-MenuItem $mView '列の幅を自動調整' { $script:App.Grid.AutoWidths() })
    [void](Add-MenuItem $mView '選択中の列まで固定' { Set-FrozenColumns $script:App.Grid.CurrentCol })
    [void](Add-MenuItem $mView '列の固定を解除' { Set-FrozenColumns -1 })
    Add-Sep $mView
    [void](Add-MenuItem $mView '1 行目（見出し）を詳細に表示' { $a = $script:App; $d = $a.Doc; if ($d -and $d.HeaderOffset -eq 1) { if ($a.Ctl.Split.Panel2Collapsed) { $a.Ctl.Split.Panel2Collapsed = $false; $a.Ctl.MiDetail.Checked = $true }; Show-RowDetail 0 } else { Set-Message '1 行目を見出しとして扱う設定ではありません' } })
    $c.MiDetail = Add-MenuItem $mView '行の詳細を表示' { $sp = $script:App.Ctl.Split; $sp.Panel2Collapsed = -not $sp.Panel2Collapsed; $this.Checked = -not $sp.Panel2Collapsed; if (-not $sp.Panel2Collapsed) { Sync-DetailFromGrid -Force } } 'F9'
    $c.MiDetail.Checked = $true
    $c.MiReadOnly = Add-MenuItem $mView '読み取り専用' { Set-ReadOnlyMode (-not $script:App.ReadOnly) } '' '' 0xE72E

    [void](Add-MenuItem $mJm 'JMeter 読み込みチェック' { Invoke-Check -Show } 'F5' '' 0xE73E)
    [void](Add-MenuItem $mJm 'JMX の CSV Data Set から設定を選ぶ…' { Invoke-JmxLinkMenu } '' '' 0xE71B)
    Add-Sep $mJm
    [void](Add-MenuItem $mJm 'フォルダ内の CSV データ分布を分析 (Excel 出力)…' { Invoke-OpenAnalyzeDialog } 'Control, Shift, D' '' 0xE9D2)
    [void](Add-MenuItem $mHelp '使い方' { Show-Help } 'F1' '' 0xE897)
    [void](Add-MenuItem $mHelp 'バージョン情報' { [void](Show-Msg ($script:ToolName + ' v' + $script:ToolVersion + "`r`nJMeter 5.6.3 の CSV Data Set Config の読み方に合わせて確認します。`r`nPowerShell " + $PSVersionTable.PSVersion.ToString() + ' / .NET ' + [Environment]::Version.ToString()) 'OK' 'info') })
    $form.MainMenuStrip = $menu

    # ---- ツールバー
    $tool = New-Object System.Windows.Forms.ToolStrip
    $tool.GripStyle = 'Hidden'
    $tool.BackColor = $T::Back
    $tool.Font = $App.Font
    $tool.ImageScalingSize = New-Object System.Drawing.Size((S 18), (S 18))
    $tool.Padding = New-Object System.Windows.Forms.Padding((S 6), (S 3), (S 6), (S 3))
    [void](Add-Tool $tool '開く' 0xE8E5 '開く (Ctrl+O)' { Invoke-OpenDialog } -ShowText)
    $c.TbSave = Add-Tool $tool '保存' 0xE74E '上書き保存 (Ctrl+S)。保存前に JMeter での読み込みを確認します' { [void](Save-Document) } -ShowText
    [void]$tool.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    $c.TbUndo = Add-Tool $tool '元に戻す' 0xE7A7 '元に戻す (Ctrl+Z)' { Invoke-GridCommand 'undo' }
    $c.TbRedo = Add-Tool $tool 'やり直し' 0xE7A6 'やり直し (Ctrl+Y)' { Invoke-GridCommand 'redo' }
    [void]$tool.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    $tbIns = Add-Tool $tool '行を挿入' 0xE710 '下に行を挿入 (Ctrl+I)' { Invoke-GridCommand 'insertBelow' } -ShowText
    $tbDup = Add-Tool $tool '複製' 0xE8C8 '行を複製 (Ctrl+D)' { Invoke-GridCommand 'duplicate' }
    $tbDel = Add-Tool $tool '削除' 0xE74D '行を削除 (Ctrl+-)' { Invoke-GridCommand 'delete' }
    $tbUp = Add-Tool $tool '上へ' 0xE74A '行を上へ移動 (Alt+↑)' { Invoke-GridCommand 'up' }
    $tbDown = Add-Tool $tool '下へ' 0xE74B '行を下へ移動 (Alt+↓)' { Invoke-GridCommand 'down' }
    [void]$tool.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    $tbAutoAdd = Add-Tool $tool '自動追加' 0xE8FD '行を自動追加 (Ctrl+Shift+A)。指定列に値を生成し、他列は空白で追加します' { Invoke-OpenFillDialog 'add' -1 } -ShowText
    $tbUpdCol = Add-Tool $tool '一括更新' 0xE70F '列を一括更新 (Ctrl+Shift+U)。既存行の指定列に値を一括反映します' { Invoke-OpenFillDialog 'update' -1 } -ShowText
    [void]$tool.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    $tbFind = Add-Tool $tool '検索' 0xE721 '検索 (Ctrl+F)' { Show-FindDialog }
    $tbGo = Add-Tool $tool '行へ移動' 0xE8AD '行へ移動 (Ctrl+G)' { Show-GoToRow }
    [void]$tool.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    $tbCheck = Add-Tool $tool 'JMeter チェック' 0xE73E 'JMeter 読み込みチェック (F5)' { Invoke-Check -Show } -ShowText
    $tbJmx = Add-Tool $tool 'JMX から設定' 0xE71B 'JMX の CSV Data Set から読み込みの設定を選ぶ' { Invoke-JmxLinkMenu }
    [void](Add-Tool $tool '分布分析' 0xE9D2 'フォルダ配下の CSV データ分布を分析して Excel に出力 (Ctrl+Shift+D)' { Invoke-OpenAnalyzeDialog } -ShowText)
    [void]$tool.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    $c.TbReadOnly = Add-Tool $tool '読み取り専用' 0xE72E '読み取り専用（誤って編集しないようにする）' { Set-ReadOnlyMode (-not $script:App.ReadOnly) } -ShowText
    $c.TbReadOnly.CheckOnClick = $false
    $help = Add-Tool $tool '使い方' 0xE897 '使い方 (F1)' { Show-Help }
    $help.Alignment = 'Right'
    $c.EditTools = @($tbIns, $tbDup, $tbDel, $tbUp, $tbDown, $tbAutoAdd, $tbUpdCol)
    $c.DocTools = @($tbFind, $tbGo, $tbCheck, $tbJmx)

    # ---- JMeter の読み込み設定
    $setPanel = New-Object System.Windows.Forms.TableLayoutPanel
    $setPanel.Dock = 'Top'
    $setPanel.AutoSize = $true
    $setPanel.ColumnCount = 1
    $setPanel.BackColor = $T::Panel
    $setPanel.Padding = New-Object System.Windows.Forms.Padding((S 10), (S 4), (S 10), (S 6))
    $row1 = New-Flow
    $row1.Dock = 'Fill'
    $pic = New-Object System.Windows.Forms.PictureBox
    $pic.Image = New-Glyph 0xE9F9 ($T::Accent) (S 18)
    $pic.SizeMode = 'AutoSize'
    $pic.Margin = New-Object System.Windows.Forms.Padding(0, (S 6), (S 2), 0)
    $row1.Controls.Add($pic)
    $row1.Controls.Add((New-Label 'JMeter の読み込み設定（CSV Data Set）' 'title'))
    $row1.Controls.Add((New-Label '連携:' 'muted'))
    $c.LinkLabel = New-Object System.Windows.Forms.LinkLabel
    $c.LinkLabel.AutoSize = $true
    $c.LinkLabel.LinkBehavior = 'HoverUnderline'
    $c.LinkLabel.ActiveLinkColor = $T::Accent
    $c.LinkLabel.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 7), (S 3), (S 3))
    $c.LinkLabel.Text = '（ファイルを開いてください）'
    $c.LinkLabel.Add_LinkClicked({ Invoke-JmxLinkMenu })
    $row1.Controls.Add($c.LinkLabel)
    $c.SetNote = New-Label '' 'muted'
    $c.SetNote.Margin = New-Object System.Windows.Forms.Padding((S 10), (S 7), (S 3), (S 3))
    $row1.Controls.Add($c.SetNote)
    $setPanel.Controls.Add($row1, 0, 0)

    $row2 = New-Flow
    $row2.Dock = 'Fill'
    $row2.Controls.Add((New-Label '区切り文字'))
    $c.SetDelim = New-Object System.Windows.Forms.ComboBox
    $c.SetDelim.Width = S 60
    $c.SetDelim.Items.AddRange(@(',', '\t', ';', '|'))
    $c.SetDelim.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), 0, (S 3))
    $row2.Controls.Add($c.SetDelim)
    $c.SetDelimName = New-Label '' 'muted'
    $c.SetDelimName.Margin = New-Object System.Windows.Forms.Padding((S 2), (S 7), (S 10), (S 3))
    $row2.Controls.Add($c.SetDelimName)
    $c.SetQuoted = New-Object System.Windows.Forms.CheckBox
    $c.SetQuoted.Text = '引用符を解釈する（quotedData）'
    $c.SetQuoted.AutoSize = $true
    $c.SetQuoted.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 6), (S 12), (S 3))
    $row2.Controls.Add($c.SetQuoted)
    $row2.Controls.Add((New-Label '文字コード'))
    $c.SetEnc = New-Object System.Windows.Forms.ComboBox
    $c.SetEnc.Width = S 110
    $c.SetEnc.Items.AddRange(@('UTF-8', 'Shift_JIS', 'MS932', 'windows-31j', 'EUC-JP', 'ISO-8859-1', 'UTF-16'))
    $c.SetEnc.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 12), (S 3))
    $row2.Controls.Add($c.SetEnc)
    $row2.Controls.Add((New-Label '変数名'))
    $c.SetVars = New-Object System.Windows.Forms.TextBox
    $c.SetVars.Width = S 250
    $c.SetVars.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 3), (S 12), (S 3))
    $row2.Controls.Add($c.SetVars)
    $c.SetIgnore = New-Object System.Windows.Forms.CheckBox
    $c.SetIgnore.Text = '1 行目を読み飛ばす（ignoreFirstLine）'
    $c.SetIgnore.AutoSize = $true
    $c.SetIgnore.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 6), (S 12), (S 3))
    $row2.Controls.Add($c.SetIgnore)
    $c.SetApply = New-Button '設定を適用' -Primary
    $c.SetApply.Enabled = $false
    $c.SetApply.Add_Click({ Set-ReadSettings (Get-SettingsFromBar); Update-SettingsBar })
    $c.SetApply.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 2), (S 3), (S 2))
    $App.ToolTip.SetToolTip($c.SetApply, 'この画面での表示と、保存前の確認に使う設定を変えます（JMX は変更しません）')
    $row2.Controls.Add($c.SetApply)
    $setPanel.Controls.Add($row2, 0, 1)
    foreach ($x in @($c.SetDelim, $c.SetEnc, $c.SetVars)) { $x.Add_TextChanged({ Update-SettingsApply }) }
    foreach ($x in @($c.SetQuoted, $c.SetIgnore)) { $x.Add_CheckedChanged({ Update-SettingsApply }) }
    $c.SetVars.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Enter' -and $script:App.Ctl.SetApply.Enabled) { $e.SuppressKeyPress = $true; $script:App.Ctl.SetApply.PerformClick() } })

    # 問題のお知らせ（読み込み・チェックの結果にエラー・警告がある場合）
    $banner = New-Object System.Windows.Forms.TableLayoutPanel
    $banner.Dock = 'Top'
    $banner.AutoSize = $true
    $banner.ColumnCount = 3
    [void]$banner.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    [void]$banner.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    [void]$banner.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    $banner.BackColor = $T::WarnSoft
    $banner.Padding = New-Object System.Windows.Forms.Padding((S 10), (S 2), (S 10), (S 2))
    $bp = New-Object System.Windows.Forms.PictureBox
    $bp.Image = New-Glyph 0xE7BA ($T::Warn) (S 16)
    $bp.SizeMode = 'AutoSize'
    $bp.Margin = New-Object System.Windows.Forms.Padding(0, (S 6), (S 4), 0)
    $banner.Controls.Add($bp, 0, 0)
    $c.BannerText = New-Label '' 'warn'
    $c.BannerText.AutoEllipsis = $true
    $c.BannerText.AutoSize = $false
    $c.BannerText.Dock = 'Fill'
    $c.BannerText.TextAlign = 'MiddleLeft'
    $banner.Controls.Add($c.BannerText, 1, 0)
    $bl = New-Object System.Windows.Forms.LinkLabel
    $bl.Text = '詳細と修正案を表示（F5）'
    $bl.AutoSize = $true
    $bl.LinkColor = $T::Warn
    $bl.ActiveLinkColor = $T::Warn
    $bl.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 6), (S 3), (S 3))
    $bl.Add_LinkClicked({ Invoke-Check -Show })
    $banner.Controls.Add($bl, 2, 0)
    $banner.Visible = $false
    $c.Banner = $banner

    # ---- 絞り込み
    $filter = New-Flow
    $filter.Dock = 'Top'
    $filter.WrapContents = $true
    $filter.AutoSize = $true
    $filter.BackColor = $T::Back
    $filter.Padding = New-Object System.Windows.Forms.Padding((S 10), (S 3), (S 10), (S 3))
    $fp = New-Object System.Windows.Forms.PictureBox
    $fp.Image = New-Glyph 0xE71C ($T::Accent) (S 16)
    $fp.SizeMode = 'AutoSize'
    $fp.Margin = New-Object System.Windows.Forms.Padding(0, (S 8), (S 2), 0)
    $filter.Controls.Add($fp)
    $filter.Controls.Add((New-Label '絞り込み'))
    $c.FilterText = New-Object System.Windows.Forms.TextBox
    $c.FilterText.Width = S 220
    $c.FilterText.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 4), (S 6), (S 3))
    $filter.Controls.Add($c.FilterText)
    $c.FilterCol = New-Object System.Windows.Forms.ComboBox
    $c.FilterCol.DropDownStyle = 'DropDownList'
    $c.FilterCol.Width = S 190
    $c.FilterCol.MaxDropDownItems = 20
    $c.FilterCol.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 4), (S 8), (S 3))
    $filter.Controls.Add($c.FilterCol)
    $c.FilterChanged = New-Object System.Windows.Forms.CheckBox
    $c.FilterChanged.Text = '変更した行'
    $c.FilterChanged.AutoSize = $true
    $c.FilterChanged.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 6), (S 6), (S 3))
    $filter.Controls.Add($c.FilterChanged)
    $c.FilterProblems = New-Object System.Windows.Forms.CheckBox
    $c.FilterProblems.Text = '問題のある行'
    $c.FilterProblems.AutoSize = $true
    $c.FilterProblems.ForeColor = $T::Warn
    $c.FilterProblems.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 6), (S 6), (S 3))
    $filter.Controls.Add($c.FilterProblems)
    $c.FilterClear = New-Button '解除'
    $c.FilterClear.Enabled = $false
    $c.FilterClear.Add_Click({ Clear-Filter })
    $filter.Controls.Add($c.FilterClear)
    $sep = New-Label '｜' 'muted'
    $sep.Margin = New-Object System.Windows.Forms.Padding((S 8), (S 7), (S 8), (S 3))
    $filter.Controls.Add($sep)
    $filter.Controls.Add((New-Label '列へ移動'))
    $c.GoCol = New-Object System.Windows.Forms.ComboBox
    $c.GoCol.DropDownStyle = 'DropDownList'
    $c.GoCol.Width = S 220
    $c.GoCol.MaxDropDownItems = 25
    $c.GoCol.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 4), (S 8), (S 3))
    $c.GoCol.Add_SelectionChangeCommitted({
            $a = $script:App
            $k = $this.SelectedIndex
            if ($k -ge 0 -and $a.Grid.RowCount -gt 0) {
                $rec = $a.Grid.ActiveRec
                if ($rec -lt 0) { $rec = $a.Grid.RecAt(0) }
                [void]$a.Grid.GoTo($rec, $k)
                try { $a.Grid.FirstDisplayedScrollingColumnIndex = $k } catch { }
                Sync-DetailFromGrid
                [void]$a.Grid.Focus()
            }
        })
    $filter.Controls.Add($c.GoCol)
    $c.ViewCount = New-Label '' 'muted'
    $filter.Controls.Add($c.ViewCount)
    $App.FilterTimer = New-Object System.Windows.Forms.Timer
    $App.FilterTimer.Interval = 350
    $App.FilterTimer.Add_Tick({ $script:App.FilterTimer.Stop(); Invoke-ApplyFilter })
    $c.FilterText.Add_TextChanged({ if ($script:App.Syncing) { return }; $script:App.FilterTimer.Stop(); $script:App.FilterTimer.Start() })
    $c.FilterText.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Enter') { $e.SuppressKeyPress = $true; $script:App.FilterTimer.Stop(); Invoke-ApplyFilter } elseif ($e.KeyCode -eq 'Escape') { $e.SuppressKeyPress = $true; Clear-Filter } })
    $c.FilterCol.Add_SelectionChangeCommitted({ Invoke-ApplyFilter })
    $c.FilterChanged.Add_CheckedChanged({ if ($script:App.Syncing) { return }; Invoke-ApplyFilter })
    $c.FilterProblems.Add_CheckedChanged({ if ($script:App.Syncing) { return }; Invoke-ApplyFilter })

    # ---- 一覧（左）と行の詳細（右）
    $split = New-Object System.Windows.Forms.SplitContainer
    $split.Dock = 'Fill'
    $split.Orientation = 'Vertical'
    $split.FixedPanel = 'Panel2'
    $split.BackColor = $T::Border
    $split.SplitterWidth = S 5
    $split.Panel1.BackColor = $T::Back
    $split.Panel2.BackColor = $T::Panel
    $c.Split = $split

    $grid = New-Object JmCsvEditor.CsvGrid
    $grid.UiScale = $App.Scale
    $grid.Font = $App.Font
    $grid.Dock = 'Fill'
    $grid.Confirm = [Func[string, bool]] { param($m) return ((Show-Msg $m 'YesNo' 'question') -eq 'Yes') }
    $grid.Notify = [Action[string]] { param($m) Set-Message $m }
    $grid.Add_CurrentCellChanged({ Sync-DetailFromGrid })
    $grid.Add_SelectionChanged({ Sync-DetailFromGrid })
    $grid.Add_DetailSyncRequested({ Sync-DetailFromGrid })
    $grid.Add_EditInDetail({
            param($s, $e)
            $a = $script:App
            if ($e.Rec -ne $a.DetailRec -or $a.Fields.Rec -ne $e.Rec) { Show-RowDetail $e.Rec $e.Col }
            $a.Syncing = $true
            try { [void]$a.Fields.SelectField($e.Col) } finally { $a.Syncing = $false }
            Read-EditorField $e.Rec $e.Col
            if ($a.Ctl.Split.Panel2Collapsed) { $a.Ctl.Split.Panel2Collapsed = $false; $a.Ctl.MiDetail.Checked = $true }
            [void]$a.Editor.Focus()
            $a.Editor.SelectionStart = $a.Editor.TextLength
            Set-Message '改行・タブを含む値・長い値は、右下の編集欄で編集します（Ctrl+Enter で反映）'
        })
    $grid.Add_DataError({ param($s, $e) $e.ThrowException = $false })
    $grid.Add_CellMouseDown({
            param($s, $e)
            $a = $script:App
            if ($e.Button -ne 'Right') { return }
            $a.MenuCol = $e.ColumnIndex
            if ($e.RowIndex -ge 0 -and $e.ColumnIndex -ge 0) {
                $sel = ($a.Grid.Rows.GetRowState($e.RowIndex) -band [System.Windows.Forms.DataGridViewElementStates]::Selected) -ne 0
                if (-not $sel) {
                    $isSel = $false
                    try { $isSel = $a.Grid.Item($e.ColumnIndex, $e.RowIndex).Selected } catch { }
                    if (-not $isSel) { $a.Grid.ClearSelection(); [void]$a.Grid.GoTo($a.Grid.RecAt($e.RowIndex), $e.ColumnIndex); Sync-DetailFromGrid }
                }
            }
        })
    $grid.Add_CellMouseClick({
            param($s, $e)
            $a = $script:App
            if ($e.Button -ne 'Right') { return }
            $pt = $a.Grid.PointToClient([System.Windows.Forms.Cursor]::Position)
            if ($e.RowIndex -lt 0 -and $e.ColumnIndex -ge 0) { $a.Ctl.HeaderMenu.Show($a.Grid, $pt) }
            elseif ($e.RowIndex -ge 0) { $a.Ctl.CellMenu.Show($a.Grid, $pt) }
        })
    $grid.Add_ColumnHeaderMouseDoubleClick({ param($s, $e) $script:App.MenuCol = $e.ColumnIndex; Invoke-RenameColumn })
    $split.Panel1.Controls.Add($grid)
    $App.Grid = $grid

    # 一覧の右クリックのメニュー
    $cm = New-Object System.Windows.Forms.ContextMenuStrip
    $cm.Font = $App.Font
    $items = @(
        @('詳細の編集欄で編集', { $script:App.Grid.RequestDetail() }, 'Ctrl+Enter', 0xE70F),
        @('-'), @('切り取り', { Invoke-GridCommand 'cut' }, 'Ctrl+X', 0xE8C6), @('コピー', { Invoke-GridCommand 'copy' }, 'Ctrl+C', 0xE8C8), @('貼り付け', { Invoke-GridCommand 'paste' }, 'Ctrl+V', 0xE77F), @('値を消去', { Invoke-GridCommand 'clear' }, 'Delete', 0xE894),
        @('-'), @('上に行を挿入', { Invoke-GridCommand 'insertAbove' }, 'Ctrl+Shift+I', 0), @('下に行を挿入', { Invoke-GridCommand 'insertBelow' }, 'Ctrl+I', 0xE710), @('行を複製', { Invoke-GridCommand 'duplicate' }, 'Ctrl+D', 0), @('行を削除', { Invoke-GridCommand 'delete' }, 'Ctrl+-', 0xE74D),
        @('-'), @('行を自動追加…', { Invoke-OpenFillDialog 'add' (Get-MenuColumn) }, 'Ctrl+Shift+A', 0xE8FD), @('この列を一括更新…', { Invoke-OpenFillDialog 'update' (Get-MenuColumn) }, 'Ctrl+Shift+U', 0xE70F),
        @('-'), @('この値で絞り込み', { Invoke-FilterByCell }, '', 0xE71C)
    )
    foreach ($it in $items) {
        if ($it[0] -eq '-') { [void]$cm.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator)); continue }
        $mi = New-Object System.Windows.Forms.ToolStripMenuItem($it[0])
        $mi.ForeColor = $T::Text
        $mi.ShortcutKeyDisplayString = $it[2]
        if ($it[3]) { $mi.Image = New-Glyph $it[3] ($T::Accent) (S 16) }
        $mi.Add_Click($it[1])
        [void]$cm.Items.Add($mi)
    }
    $c.CellMenu = $cm
    $hm = New-Object System.Windows.Forms.ContextMenuStrip
    $hm.Font = $App.Font
    $hitems = @(
        @('列名（変数名）を変更…', { Invoke-RenameColumn }, 0xE8AC), @('左に列を挿入…', { Invoke-InsertColumn $false }, 0), @('右に列を挿入…', { Invoke-InsertColumn $true }, 0xE710), @('列を削除…', { Invoke-DeleteColumn }, 0xE74D),
        @('-'), @('この列で自動追加…', { Invoke-OpenFillDialog 'add' (Get-MenuColumn) }, 0xE8FD), @('この列を一括更新…', { Invoke-OpenFillDialog 'update' (Get-MenuColumn) }, 0xE70F),
        @('-'), @('この列まで固定', { Set-FrozenColumns (Get-MenuColumn) }, 0xE718), @('列の固定を解除', { Set-FrozenColumns -1 }, 0), @('列の幅を自動調整', { $script:App.Grid.AutoWidths() }, 0),
        @('-'), @('この列で絞り込み', { $a = $script:App; $a.Ctl.FilterCol.SelectedIndex = (Get-MenuColumn) + 1; $a.Ctl.FilterText.Focus() }, 0xE71C)
    )
    foreach ($it in $hitems) {
        if ($it[0] -eq '-') { [void]$hm.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator)); continue }
        $mi = New-Object System.Windows.Forms.ToolStripMenuItem($it[0])
        $mi.ForeColor = $T::Text
        if ($it[2]) { $mi.Image = New-Glyph $it[2] ($T::Accent) (S 16) }
        $mi.Add_Click($it[1])
        [void]$hm.Items.Add($mi)
    }
    $c.HeaderMenu = $hm

    # ---- 行の詳細（右）
    $dp = New-Object System.Windows.Forms.TableLayoutPanel
    $dp.Dock = 'Fill'
    $dp.ColumnCount = 1
    $dp.RowCount = 4
    $dp.BackColor = $T::Panel
    $dp.Padding = New-Object System.Windows.Forms.Padding((S 10), (S 6), (S 10), (S 8))
    [void]$dp.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    [void]$dp.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    [void]$dp.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    [void]$dp.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
    $dh = New-Object System.Windows.Forms.TableLayoutPanel
    $dh.Dock = 'Fill'
    $dh.AutoSize = $true
    $dh.ColumnCount = 3
    [void]$dh.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    [void]$dh.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    [void]$dh.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    $c.DetailTitle = New-Label '行の詳細' 'title'
    $c.DetailTitle.Font = New-Object System.Drawing.Font($App.FontName, 11, [System.Drawing.FontStyle]::Bold)
    $dh.Controls.Add($c.DetailTitle, 0, 0)
    $prev = New-Button '' -Glyph 0xE76B
    $prev.Padding = New-Object System.Windows.Forms.Padding((S 4), (S 2), (S 4), (S 2))
    $App.ToolTip.SetToolTip($prev, '前の行 (Ctrl+PageUp)')
    $prev.Add_Click({ Move-DetailRow -1 })
    $c.DetailPrev = $prev
    $next = New-Button '' -Glyph 0xE76C
    $next.Padding = New-Object System.Windows.Forms.Padding((S 4), (S 2), (S 4), (S 2))
    $App.ToolTip.SetToolTip($next, '次の行 (Ctrl+PageDown)')
    $next.Add_Click({ Move-DetailRow 1 })
    $c.DetailNext = $next
    $dh.Controls.Add($prev, 1, 0)
    $dh.Controls.Add($next, 2, 0)
    $c.DetailSub = New-Label '' 'muted'
    $c.DetailSub.Margin = New-Object System.Windows.Forms.Padding((S 3), 0, (S 3), (S 2))
    $dh.Controls.Add($c.DetailSub, 0, 1)
    $dh.SetColumnSpan($c.DetailSub, 3)
    $dp.Controls.Add($dh, 0, 0)
    $c.DetailProblem = New-Label '' 'warnbold'
    $c.DetailProblem.MaximumSize = New-Object System.Drawing.Size((S 520), 0)
    $c.DetailProblem.Visible = $false
    $dp.Controls.Add($c.DetailProblem, 0, 1)
    $c.FieldFilter = New-Object System.Windows.Forms.TextBox
    $c.FieldFilter.Dock = 'Fill'
    $c.FieldFilter.Margin = New-Object System.Windows.Forms.Padding((S 3), (S 4), (S 3), (S 6))
    $c.FieldFilter.Add_TextChanged({
            $a = $script:App
            if ($a.Syncing -or $null -eq $a.Doc) { return }
            $a.Fields.SetFilter($this.Text)
            $col = $a.Fields.CurrentField
            if ($col -lt 0 -and $a.Fields.FieldCount -gt 0) {
                $a.Syncing = $true
                try { [void]$a.Fields.SelectFirstField() } finally { $a.Syncing = $false }
                $col = $a.Fields.CurrentField
            }
            if ($col -ne $a.EdCol -or $a.Fields.Rec -ne $a.EdRec) {
                Save-Editor
                Read-EditorField $a.Fields.Rec $col
                if ($col -ge 0 -and $a.Fields.Rec -ge $a.Doc.HeaderOffset -and $a.Grid.CurrentCol -ne $col) {
                    $a.Syncing = $true
                    try { $a.Grid.SyncColumnFromDetail($a.Fields.Rec, $col) } finally { $a.Syncing = $false }
                    Update-Position
                }
            }
        })
    $dp.Controls.Add($c.FieldFilter, 0, 2)
    $ds = New-Object System.Windows.Forms.SplitContainer
    $ds.Dock = 'Fill'
    $ds.Orientation = 'Horizontal'
    $ds.BackColor = $T::Panel
    $ds.SplitterWidth = S 6
    $c.DetailSplit = $ds
    $fields = New-Object JmCsvEditor.FieldGrid
    $fields.Font = $App.Font
    $fields.ApplyScale($App.Scale)
    $fields.Dock = 'Fill'
    $fields.Notify = [Action[string]] { param($m) Set-Message $m }
    $fields.Add_CurrentCellChanged({
            $a = $script:App
            if ($a.Syncing -or $null -eq $a.Doc) { return }
            $col = $a.Fields.CurrentField
            if ($col -eq $a.EdCol -and $a.Fields.Rec -eq $a.EdRec) { return }
            Save-Editor
            Read-EditorField $a.Fields.Rec $col
            if ($col -ge 0 -and $a.Fields.Rec -ge $a.Doc.HeaderOffset -and $a.Grid.CurrentCol -ne $col) {
                $a.Syncing = $true
                try { $a.Grid.SyncColumnFromDetail($a.Fields.Rec, $col) } finally { $a.Syncing = $false }
                Update-Position
            }
        })
    $fields.Add_EditInEditor({ param($s, $e) $a = $script:App; if ($a.EdCol -ne $e.Col -or $a.EdRec -ne $e.Rec) { Save-Editor; Read-EditorField $e.Rec $e.Col }; [void]$a.Editor.Focus(); $a.Editor.SelectionStart = $a.Editor.TextLength })
    $fields.Add_UndoRequested({ Invoke-GridCommand 'undo' })
    $fields.Add_RedoRequested({ Invoke-GridCommand 'redo' })
    $fields.Add_DataError({ param($s, $e) $e.ThrowException = $false })
    $ds.Panel1.Controls.Add($fields)
    $App.Fields = $fields

    $ep = New-Object System.Windows.Forms.TableLayoutPanel
    $ep.Dock = 'Fill'
    $ep.ColumnCount = 1
    $ep.RowCount = 4
    $ep.BackColor = $T::Panel
    [void]$ep.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    [void]$ep.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    [void]$ep.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
    [void]$ep.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
    $c.FieldTitle = New-Label '値の編集' 'title'
    $ep.Controls.Add($c.FieldTitle, 0, 0)
    $c.FieldInfo = New-Label '' 'muted'
    $c.FieldInfo.Margin = New-Object System.Windows.Forms.Padding((S 3), 0, (S 3), (S 4))
    $c.FieldInfo.MaximumSize = New-Object System.Drawing.Size((S 560), 0)
    $ep.Controls.Add($c.FieldInfo, 0, 1)
    $ed = New-Object System.Windows.Forms.TextBox
    $ed.Multiline = $true
    $ed.AcceptsReturn = $true
    $ed.AcceptsTab = $true
    $ed.ScrollBars = 'Both'
    $ed.WordWrap = [bool]$App.Conf.WordWrap
    if ($ed.WordWrap) { $ed.ScrollBars = 'Vertical' }
    $ed.Dock = 'Fill'
    $ed.MaxLength = 0
    $ed.Font = New-Object System.Drawing.Font($App.FontName, 10)
    $ed.BorderStyle = 'FixedSingle'
    $ed.HideSelection = $false
    $ed.Add_TextChanged({ $a = $script:App; if ($a.EdLoading) { return }; $a.EdDirty = ($a.Editor.Text -cne $a.EdBase); Update-EditorInfo })
    $ed.Add_Leave({
            $a = $script:App
            if ($a -and $a.Form -and $a.Ctl.EdRevert) {
                $ac = $a.Form.ActiveControl
                while ($ac -is [System.Windows.Forms.ContainerControl] -and $ac.ActiveControl) { $ac = $ac.ActiveControl }
                if ([object]::ReferenceEquals($ac, $a.Ctl.EdRevert)) { return }
            }
            Save-Editor
        })
    $ed.Add_KeyDown({
            param($s, $e)
            if ($e.Control -and $e.KeyCode -eq 'Enter') { $e.SuppressKeyPress = $true; Save-Editor; Set-Message '値を反映しました（元に戻す: Ctrl+Z）' }
            elseif ($e.KeyCode -eq 'Escape') { $e.SuppressKeyPress = $true; Undo-Editor }
            elseif ($e.Control -and $e.KeyCode -eq 'A') { $e.SuppressKeyPress = $true; $this.SelectAll() }
        })
    $ep.Controls.Add($ed, 0, 2)
    $App.Editor = $ed
    $eb = New-Flow
    $eb.Dock = 'Fill'
    $eb.Margin = New-Object System.Windows.Forms.Padding(0, (S 4), 0, 0)
    $c.EdApply = New-Button '反映 (Ctrl+Enter)' -Primary -Glyph 0xE73E
    $c.EdApply.Add_Click({ Save-Editor; Set-Message '値を反映しました（元に戻す: Ctrl+Z）' })
    $c.EdRevert = New-Button '取り消し (Esc)'
    $c.EdRevert.Add_Click({ Undo-Editor })
    $wrap = New-Object System.Windows.Forms.CheckBox
    $wrap.Text = '折り返して表示'
    $wrap.AutoSize = $true
    $wrap.Checked = $ed.WordWrap
    $wrap.Margin = New-Object System.Windows.Forms.Padding((S 8), (S 7), (S 3), (S 3))
    $wrap.Add_CheckedChanged({ $a = $script:App; $a.Editor.WordWrap = $this.Checked; $a.Editor.ScrollBars = $(if ($this.Checked) { 'Vertical' } else { 'Both' }); $a.Conf.WordWrap = $this.Checked })
    $eb.Controls.AddRange(@($c.EdApply, $c.EdRevert, $wrap))
    $ep.Controls.Add($eb, 0, 3)
    $ds.Panel2.Controls.Add($ep)
    $dp.Controls.Add($ds, 0, 3)
    $split.Panel2.Controls.Add($dp)

    # ---- ステータスバー
    $status = New-Object System.Windows.Forms.StatusStrip
    $status.Font = $App.Font
    $status.BackColor = $T::Panel
    $status.SizingGrip = $true
    $c.StMsg = New-Object System.Windows.Forms.ToolStripStatusLabel
    $c.StMsg.Spring = $true
    $c.StMsg.TextAlign = 'MiddleLeft'
    $c.StMsg.ForeColor = $T::Text
    $c.StPos = New-Object System.Windows.Forms.ToolStripStatusLabel
    $c.StPos.ForeColor = $T::Muted
    $c.StEnc = New-Object System.Windows.Forms.ToolStripDropDownButton
    $c.StEnc.ToolTipText = '保存する文字コード（クリックで変更）'
    foreach ($k in [JmCsvEditor.Codec]::SaveKeys) {
        $mi = New-Object System.Windows.Forms.ToolStripMenuItem([JmCsvEditor.Codec]::EncLabel($k))
        $mi.Tag = $k
        $mi.Add_Click({ $d = $script:App.Doc; if ($d) { if ($d.ReadOnly) { Set-Message '読み取り専用です'; return }; $d.SaveEncKey = $(if ($this.Tag -eq $d.EncKey) { [NullString]::Value } else { [string]$this.Tag }); $script:App.CheckStale = $true; Update-EncodingMenu; Update-CheckStatus } })
        [void]$c.StEnc.DropDownItems.Add($mi)
    }
    $c.StEnc.Add_DropDownOpening({ Update-EncodingMenu })
    $c.StNl = New-Object System.Windows.Forms.ToolStripDropDownButton
    $c.StNl.ToolTipText = '保存する改行コード（クリックで変更）'
    foreach ($k in @(@('keep', '元のまま'), @('CRLF', 'CRLF（Windows）'), @('LF', 'LF（Linux）'))) {
        $mi = New-Object System.Windows.Forms.ToolStripMenuItem($k[1])
        $mi.Tag = $k[0]
        $mi.Add_Click({ $d = $script:App.Doc; if ($d) { if ($d.ReadOnly) { Set-Message '読み取り専用です'; return }; $d.NewlineMode = $this.Tag; Update-EncodingMenu } })
        [void]$c.StNl.DropDownItems.Add($mi)
    }
    $c.StNl.Add_DropDownOpening({ Update-EncodingMenu })
    $c.StFormat = New-Object System.Windows.Forms.ToolStripStatusLabel
    $c.StSize = New-Object System.Windows.Forms.ToolStripStatusLabel
    $c.StChanged = New-Object System.Windows.Forms.ToolStripStatusLabel
    $c.StCheck = New-Object System.Windows.Forms.ToolStripStatusLabel
    $c.StCheck.Font = $App.FontBold
    $c.StCheck.ToolTipText = 'クリックすると JMeter 読み込みチェックの詳細を表示します (F5)'
    $c.StCheck.Add_Click({ Invoke-Check -Show })
    foreach ($x in @($c.StPos, $c.StFormat, $c.StSize, $c.StChanged, $c.StCheck)) {
        $x.BorderSides = 'Left'
        $x.BorderStyle = 'Etched'
        $x.Padding = New-Object System.Windows.Forms.Padding((S 4), 0, (S 4), 0)
    }
    [void]$status.Items.AddRange(@($c.StMsg, $c.StPos, $c.StEnc, $c.StNl, $c.StFormat, $c.StSize, $c.StChanged, $c.StCheck))

    # ---- 配置（上から: メニュー・ツールバー・設定・お知らせ・絞り込み・本体・ステータスバー）
    $line1 = New-Object System.Windows.Forms.Panel
    $line1.Dock = 'Top'; $line1.Height = 1; $line1.BackColor = $T::Border
    $line2 = New-Object System.Windows.Forms.Panel
    $line2.Dock = 'Top'; $line2.Height = 1; $line2.BackColor = $T::Border
    $accent = New-Object System.Windows.Forms.Panel
    $accent.Dock = 'Top'; $accent.Height = [Math]::Max(2, (S 2)); $accent.BackColor = $T::Accent
    $form.Controls.Add($split)
    foreach ($x in @($line2, $filter, $banner, $line1, $setPanel, $accent, $tool, $menu)) { $form.Controls.Add($x) }
    $form.Controls.Add($status)
    $split.BringToFront()

    # ---- フォームの出来事
    $form.Add_Load({
            $a = $script:App
            [JmCsvEditor.Native]::Cue($a.Ctl.FilterText, 'すべての列から文字を探す')
            [JmCsvEditor.Native]::Cue($a.Ctl.FieldFilter, '変数名・値で項目を絞り込み')
            [JmCsvEditor.Native]::Cue($a.Ctl.SetVars, '空欄 = 1 行目を変数名として読む')
            $sp = $a.Ctl.Split
            $want = [int]$a.Conf.Split
            if ($want -lt (S 300) -or $want -gt $sp.Width - (S 300)) { $want = [int]($sp.Width * 0.6) }
            $sp.SplitterDistance = $want
            $sp.Panel2MinSize = S 300
            $sp.Panel1MinSize = S 300
            $dsx = $a.Ctl.DetailSplit
            $dw = [int]$a.Conf.DetailSplit
            if ($dw -lt (S 120) -or $dw -gt $dsx.Height - (S 120)) { $dw = [int]($dsx.Height * 0.56) }
            $dsx.SplitterDistance = $dw
            Update-SettingsBar
            Update-Title
            Update-Status
            Update-CheckStatus
            Show-RowDetail -1
            if ($a.ReadOnly) { Set-ReadOnlyMode $true }
        })
    $form.Add_Shown({
            $a = $script:App
            [JmCsvEditor.Native]::HideConsole()
            if ($a.StartupPath) { $p = $a.StartupPath; $a.StartupPath = $null; Open-CsvFile $p -NoConfirm }
            else { Set-Message 'ファイルを開いてください（開く: Ctrl+O・このウィンドウにドラッグ＆ドロップ・新規作成: Ctrl+N）' }
        })
    $form.Add_FormClosing({
            param($s, $e)
            if (-not (Confirm-Discard)) { $e.Cancel = $true; return }
            Save-Conf
        })
    $form.Add_Activated({ Test-ExternalChange })
    $form.Add_DragEnter({ param($s, $e) if ($e.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) { $e.Effect = 'Copy' } })
    $form.Add_DragDrop({ param($s, $e) $files = $e.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop); if ($files -and $files.Count -gt 0) { Open-CsvFile ([string]$files[0]) } })
    $form.Add_KeyDown({
            param($s, $e)
            if ($e.Control -and $e.KeyCode -eq 'PageUp') { $e.Handled = $true; $e.SuppressKeyPress = $true; Move-DetailRow -1 }
            elseif ($e.Control -and $e.KeyCode -eq 'PageDown') { $e.Handled = $true; $e.SuppressKeyPress = $true; Move-DetailRow 1 }
        })
    return $form
}
function Set-FrozenColumns([int]$col) {
    $g = $script:App.Grid
    if ($null -eq $script:App.Doc -or $g.ColumnCount -eq 0) { return }
    for ($k = $g.ColumnCount - 1; $k -ge 0; $k--) { if ($g.Columns[$k].Frozen) { $g.Columns[$k].Frozen = $false } }
    if ($col -ge 0) {
        $lim = [Math]::Min($col, $g.ColumnCount - 1)
        for ($k = 0; $k -le $lim; $k++) { $g.Columns[$k].Frozen = $true }
        Set-Message (($lim + 1).ToString() + ' 列目まで固定しました')
    } else { Set-Message '列の固定を解除しました' }
}
function Invoke-FilterByCell {
    $a = $script:App
    $g = $a.Grid
    if ($null -eq $a.Doc -or $null -eq $g) { return }
    $rec = $g.ActiveRec
    $col = $g.CurrentCol
    if ($col -lt 0 -and $a.Fields -and $a.Fields.CurrentField -ge 0) { $col = $a.Fields.CurrentField }
    if ($rec -lt 0 -or $col -lt 0) { return }
    $v = $a.Doc.Recs[$rec].Get($col)
    if (-not $v) { Set-Message '空の値では絞り込めません'; return }
    $a.Syncing = $true
    try {
        $a.Ctl.FilterCol.SelectedIndex = $col + 1
        $a.Ctl.FilterText.Text = $v
    } finally { $a.Syncing = $false }
    if ($a.FilterTimer) { $a.FilterTimer.Stop() }
    Invoke-ApplyFilter
}
function Invoke-OpenDialog {
    $App = $script:App
    if (-not (Confirm-Discard)) { return }
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = 'テストデータを開く'
    $dlg.Filter = 'CSV / TSV ファイル (*.csv;*.tsv;*.txt;*.dat)|*.csv;*.tsv;*.txt;*.dat|すべてのファイル (*.*)|*.*'
    if ($App.Doc -and $App.Doc.Path) { $dlg.InitialDirectory = [IO.Path]::GetDirectoryName($App.Doc.Path) }
    elseif ($App.Conf.Recent.Count -gt 0) { try { $dlg.InitialDirectory = [IO.Path]::GetDirectoryName($App.Conf.Recent[0]) } catch { } }
    if ($dlg.ShowDialog($App.Form) -eq 'OK') { $p = $dlg.FileName; $dlg.Dispose(); Open-CsvFile $p -NoConfirm; return }
    $dlg.Dispose()
}
function Update-RecentMenu {
    $App = $script:App
    $m = $App.Ctl.Recent
    $m.DropDownItems.Clear()
    $list = @($App.Conf.Recent | Where-Object { $_ })
    if ($list.Count -eq 0) { $x = $m.DropDownItems.Add('（なし）'); $x.Enabled = $false; return }
    $k = 1
    foreach ($p in $list) {
        $mi = New-Object System.Windows.Forms.ToolStripMenuItem(('&' + ($k % 10) + '  ' + $p))
        $mi.Tag = $p
        $mi.ForeColor = [JmCsvEditor.Theme]::Text
        if (-not (Test-Path -LiteralPath $p)) { $mi.ForeColor = [JmCsvEditor.Theme]::Muted }
        $mi.Add_Click({ Open-CsvFile ([string]$this.Tag) })
        [void]$m.DropDownItems.Add($mi)
        $k++
    }
}
function Test-ExternalChange {
    $App = $script:App
    if ($App.CheckingExternal -or $null -eq $App.Doc -or -not $App.Doc.Path -or $null -eq $App.FileStamp) { return }
    $p = $App.Doc.Path
    if (-not (Test-Path -LiteralPath $p -PathType Leaf)) { return }
    $fi = Get-Item -LiteralPath $p
    if ($fi.Length -eq $App.FileStamp.Size -and $fi.LastWriteTimeUtc -eq $App.FileStamp.Time) { return }
    $key = [string]$fi.Length + '|' + $fi.LastWriteTimeUtc.Ticks
    if ($App.IgnoredStamp -eq $key) { return }
    $App.CheckingExternal = $true
    try {
        $m = 'ほかのアプリでファイルが変更されました。読み直しますか？'
        if (Test-DocDirty) { $m += "`r`n（このアプリで編集した内容は失われます。［いいえ］を選ぶと、このまま編集を続けられます）" }
        $r = Show-Msg ($m + "`r`n" + $p) 'YesNo' 'question'
        if ($r -eq 'Yes') {
            $info = @{ Settings = $App.Doc.S.Clone(); Link = $App.Link; Note = $App.LinkNote }
            Open-CsvFile $p -NoConfirm $info
        } else { $App.IgnoredStamp = $key }
    } finally { $App.CheckingExternal = $false }
}

function Start-Gui {
    [JmCsvEditor.Native]::DpiAware()
    [System.Windows.Forms.Application]::EnableVisualStyles()
    try { [System.Windows.Forms.Application]::SetCompatibleTextRenderingDefault($false) } catch { }
    try { [System.Windows.Forms.Application]::SetUnhandledExceptionMode([System.Windows.Forms.UnhandledExceptionMode]::CatchException) } catch { }
    [System.Windows.Forms.Application]::add_ThreadException({ param($s, $e) Show-ErrorBox $e.Exception })
    Initialize-AppState
    [void](New-MainForm)
    if ($Path) { $script:App.StartupPath = Resolve-UserPath $Path }
    [System.Windows.Forms.Application]::Run($script:App.Form)
}
function Initialize-AppState {
    $g = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero)
    $scale = $g.DpiX / 96.0
    $g.Dispose()
    $fontName = Get-UiFontName
    $script:App = @{
        Doc = $null; Form = $null; Grid = $null; Fields = $null; Editor = $null; Icon = $null; ToolTip = $null
        Scale = $scale; FontName = $fontName
        Font = (New-Object System.Drawing.Font($fontName, 9.75)); FontBold = (New-Object System.Drawing.Font($fontName, 9.75, [System.Drawing.FontStyle]::Bold))
        Link = $null; LinkNote = ''; LinkSettings = $null; FileStamp = $null; IgnoredStamp = ''; CheckingExternal = $false
        DetailRec = -1; EdRec = -1; EdCol = -1; EdDirty = $false; EdLoading = $false; EdNl = "`r`n"; EdBase = ''
        Syncing = $false; SettingsLoading = $false; LastCheck = $null; CheckStale = $true; ReadOnly = [bool]$ReadOnly
        Conf = (Read-Conf); FindDlg = $null; CheckDlg = $null; LastFind = $null; LastFill = $null; LastAddedRange = $null
        MenuCol = -1; StartupPath = $null; JobCancelled = $false; LastLoadMs = 0; Ctl = @{}
    }
}

function Invoke-Main {
    if ($Help -or $Path -in @('/?', '-?', '-h', '--help') -or ($Rest -and ($Rest -contains '/?' -or $Rest -contains '-?' -or $Rest -contains '-h' -or $Rest -contains '--help'))) { Show-Usage; return 0 }
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
        Write-Host '[ERROR] CSV エディタの実行には Windows PowerShell 5.1 と Windows Forms が必要です'
        return 3
    }
    $modeCount = ([int][bool]$Check) + ([int][bool]$Analyze) + ([int][bool]$AutoAdd) + ([int][bool]$UpdateColumn)
    if ($modeCount -gt 1) {
        Write-Host '[ERROR] -Check / -Analyze / -AutoAdd / -UpdateColumn は同時に指定できません。'
        return 3
    }
    # Windows PowerShell 5.1（STA）で動かす。PowerShell 7 などから起動された場合は、Windows PowerShell で起動し直す
    $needRelaunch = ($PSVersionTable.PSEdition -eq 'Core') -or ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne [System.Threading.ApartmentState]::STA)
    if ($needRelaunch) {
        $exe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        if (-not (Test-Path -LiteralPath $exe)) { Write-Host '[ERROR] Windows PowerShell 5.1 が見つかりません（Windows 11 で実行してください）'; return 3 }
        $argList = @('-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-File', $PSCommandPath)
        foreach ($k in $script:BoundParams.Keys) {
            $v = $script:BoundParams[$k]
            if ($k -eq 'Rest') { continue }
            if ($v -is [System.Management.Automation.SwitchParameter]) { if ($v.IsPresent) { $argList += ('-' + $k) } }
            else { $argList += ('-' + $k); $argList += [string]$v }
        }
        $quoteArg = {
            param([string]$a)
            if ($null -eq $a -or $a.Length -eq 0) { return '""' }
            if ($a -notmatch '[\s"]') { return $a }
            $sb = New-Object System.Text.StringBuilder
            [void]$sb.Append('"')
            $bs = 0
            for ($idx = 0; $idx -lt $a.Length; $idx++) {
                $ch = $a[$idx]
                if ($ch -eq '\') { $bs++ }
                elseif ($ch -eq '"') {
                    if ($bs -gt 0) { [void]$sb.Append('\', $bs * 2); $bs = 0 }
                    [void]$sb.Append('\"')
                } else {
                    if ($bs -gt 0) { [void]$sb.Append('\', $bs); $bs = 0 }
                    [void]$sb.Append($ch)
                }
            }
            if ($bs -gt 0) { [void]$sb.Append('\', $bs * 2) }
            [void]$sb.Append('"')
            return $sb.ToString()
        }
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $exe
        $psi.Arguments = (@($argList | ForEach-Object { & $quoteArg $_ }) -join ' ')
        $psi.UseShellExecute = $false
        $proc = [System.Diagnostics.Process]::Start($psi)
        $proc.WaitForExit()
        return [int]$proc.ExitCode
    }
    try { Initialize-Core }
    catch {
        $m = '中核の部品（C#）を準備できませんでした: ' + $_.Exception.Message
        if ($Check -or $Analyze -or $AutoAdd -or $UpdateColumn) { Write-Host ('[ERROR] ' + $m); return 3 }
        Add-Type -AssemblyName System.Windows.Forms
        [void][System.Windows.Forms.MessageBox]::Show($m, $script:ToolName)
        return 3
    }
    if ($Check) { return (Invoke-CheckMode) }
    if ($Analyze) { return (Invoke-AnalyzeMode) }
    if ($AutoAdd -or $UpdateColumn) { return (Invoke-BatchFillMode) }
    try { Start-Gui }
    catch {
        try { Write-ErrorLog $_.Exception } catch { }
        [void][System.Windows.Forms.MessageBox]::Show(('起動できませんでした: ' + $_.Exception.Message), $script:ToolName)
        return 3
    }
    return 0
}

if ($MyInvocation.InvocationName -ne '.') {
    $code = Invoke-Main
    exit $code
}
