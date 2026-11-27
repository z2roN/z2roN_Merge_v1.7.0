using System.Diagnostics;
using System.Globalization;
using System.Text;
using ExcelDataReader;

namespace ZMerge;

// =====================================================================================
//  엑셀(.xls/.xlsx) → CSV 변환
//   - 병합 데이터(DB)와 무관하게, 파일을 골라 CSV 파일로 바꿔 저장하는 독립 기능입니다.
//   - 첫 시트만 변환. 파일을 한 줄씩 읽어 바로 쓰므로 30~40만 행 이상도 메모리를 적게 씁니다.
//   - 숫자는 지수(1.23E+12) 없이 풀어서 쓰고, 날짜는 yyyy-MM-dd 로 씁니다.
//   - 이미 있는 파일은 덮어쓰지 않고 " (1)" 을 붙여 새 이름으로 저장합니다.
//   - .csv/.txt 를 고르면 인코딩만 바꿔(예: 한글 ANSI → UTF-8) 저장할 수도 있습니다.
// =====================================================================================
public static class CsvConverter
{
    static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    static string Fmt(object v)
    {
        switch (v)
        {
            case null: return "";
            case double d: return (d == Math.Floor(d) && Math.Abs(d) < 9e15) ? ((long)d).ToString(Inv) : d.ToString("0.###############", Inv);
            case DateTime dt: return dt.TimeOfDay == TimeSpan.Zero ? dt.ToString("yyyy-MM-dd") : dt.ToString("yyyy-MM-dd HH:mm:ss");
            case bool b: return b ? "TRUE" : "FALSE";
            case string s: return s;
            default: return Convert.ToString(v, Inv) ?? "";
        }
    }

    static string Q(string s) => s.IndexOfAny(new[] { ',', '"', '\n', '\r' }) >= 0 ? "\"" + s.Replace("\"", "\"\"") + "\"" : s;

    /// 저장할 파일 경로 정하기: 같은 폴더의 원본 .csv 를 덮어쓰지 않도록, 이미 있으면 " (1)", " (2)" ... 를 붙임
    public static string UniquePath(string src, string outDir)
    {
        string dir = string.IsNullOrWhiteSpace(outDir) ? Path.GetDirectoryName(Path.GetFullPath(src)) : outDir;
        string name = Path.GetFileNameWithoutExtension(src);
        string p = Path.Combine(dir, name + ".csv");
        for (int i = 1; File.Exists(p) || string.Equals(Path.GetFullPath(p), Path.GetFullPath(src), StringComparison.OrdinalIgnoreCase); i++)
            p = Path.Combine(dir, name + " (" + i + ").csv");
        return p;
    }

    /// 한 파일을 CSV 로 변환. 반환: 데이터 행 수(머리글 제외)
    public static long ConvertFile(string src, string dst, Encoding enc, IProgress<string> prog, CancellationToken ct)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        string ext = Path.GetExtension(src).ToLowerInvariant();
        string tmp = dst + ".tmp";
        try
        {
            using var fs = new FileStream(src, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            var cfg = new ExcelReaderConfiguration { FallbackEncoding = Encoding.GetEncoding(949) };
            using IExcelDataReader r = (ext == ".csv" || ext == ".txt") ? ExcelReaderFactory.CreateCsvReader(fs, cfg) : ExcelReaderFactory.CreateReader(fs, cfg);
            if (!r.Read()) throw new InvalidOperationException("빈 파일입니다.");

            // 머리글 기준 열 수 (오른쪽 끝의 완전히 빈 열은 제외)
            int n = r.FieldCount;
            var head = new string[n];
            for (int i = 0; i < n; i++) head[i] = Fmt(r.GetValue(i)).Trim();
            while (n > 0 && head[n - 1] == "") n--;
            if (n == 0) throw new InvalidOperationException("첫 행(머리글)이 비어 있습니다.");

            long rows = 0, read = 0;
            using (var sw = new StreamWriter(tmp, false, enc))
            {
                var sb = new StringBuilder();
                sw.WriteLine(string.Join(",", head.Take(n).Select((h, i) => Q(h == "" ? "열" + (i + 1) : h))));
                while (r.Read())
                {
                    if ((++read & 1023) == 0)
                    {
                        ct.ThrowIfCancellationRequested();
                        if ((read & 0x3FFF) == 0) prog?.Report($"{Path.GetFileName(src)}  {read:N0}행 변환 중...");
                    }
                    sb.Clear();
                    bool any = false;
                    int w = Math.Min(n, r.FieldCount);
                    for (int i = 0; i < n; i++)
                    {
                        if (i > 0) sb.Append(',');
                        if (i >= w) continue;
                        var s = Fmt(r.GetValue(i));
                        if (s.Length > 0) { any = true; sb.Append(Q(s)); }
                    }
                    if (!any) continue;            // 완전히 빈 줄은 건너뜀
                    sw.WriteLine(sb.ToString());
                    rows++;
                }
            }
            File.Move(tmp, dst, true);
            return rows;
        }
        finally { try { if (File.Exists(tmp)) File.Delete(tmp); } catch { } }
    }
}

public partial class MainForm
{
    /// [엑셀 → CSV 변환] 창
    void CsvConvertDialog()
    {
        using var f = new Form { Text = "엑셀 → CSV 변환", ClientSize = new Size(640, 586), StartPosition = FormStartPosition.CenterParent, FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false, ShowInTaskbar = false, Font = new Font("Malgun Gothic", 9.5f), BackColor = Color.White, AllowDrop = true };
        var title = new Label { Left = 12, Top = 10, Width = 616, Height = 22, Text = "변환할 파일 (엑셀 .xls/.xlsx, 또는 .csv — 여기에 끌어다 놓아도 됩니다)", ForeColor = BlueDark, Font = new Font("Malgun Gothic", 9.5f, FontStyle.Bold) };
        var lb = new ListBox { Left = 12, Top = 36, Width = 500, Height = 180, SelectionMode = SelectionMode.MultiExtended, HorizontalScrollbar = true, AllowDrop = true };
        var bAdd = MakeButton("파일 추가...", null, 1); bAdd.Left = 524; bAdd.Top = 36;
        var bDel = MakeButton("선택 제거", null, 0); bDel.Left = 524; bDel.Top = 80;
        var bClr = MakeButton("비우기", null, 0); bClr.Left = 524; bClr.Top = 124;
        foreach (var b in new[] { bAdd, bDel, bClr }) { b.AutoSize = false; b.Width = 104; }

        var lblEnc = new Label { Left = 12, Top = 228, Width = 616, Height = 20, Text = "저장 형식 (인코딩)", ForeColor = BlueDark, Font = new Font("Malgun Gothic", 9.5f, FontStyle.Bold) };
        var rBom = new RadioButton { Left = 20, Top = 252, Width = 600, Height = 24, Text = "UTF-8 (BOM 포함) — 권장: 엑셀에서 열어도 한글이 안 깨지고, z2roN_Proj 올리기에도 좋음", Checked = true };
        var rUtf = new RadioButton { Left = 20, Top = 278, Width = 600, Height = 24, Text = "UTF-8 (BOM 없음)" };
        var rAnsi = new RadioButton { Left = 20, Top = 304, Width = 600, Height = 24, Text = "한글 ANSI (CP949) — 아주 오래된 프로그램용" };

        var chkSame = new CheckBox { Left = 12, Top = 340, Width = 616, Height = 24, Text = "원본 파일과 같은 폴더에 저장", Checked = true };
        var tbDir = new TextBox { Left = 12, Top = 368, Width = 500, Enabled = false };
        var bDir = MakeButton("폴더 찾기...", null, 0); bDir.AutoSize = false; bDir.Width = 104; bDir.Left = 524; bDir.Top = 364; bDir.Enabled = false;
        var tbLog = new TextBox { Left = 12, Top = 404, Width = 616, Height = 106, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, BackColor = BlueSoft };
        var pb = new ProgressBar { Left = 12, Top = 518, Width = 616, Height = 10, Style = ProgressBarStyle.Marquee, Visible = false };
        var bGo = MakeButton("변환 시작", null, 1); bGo.AutoSize = false; bGo.Width = 120; bGo.Left = 12; bGo.Top = 538;
        var bStop = MakeButton("중지", null, 2); bStop.AutoSize = false; bStop.Width = 80; bStop.Left = 142; bStop.Top = 538; bStop.Enabled = false;
        var bOpen = MakeButton("폴더 열기", null, 0); bOpen.AutoSize = false; bOpen.Width = 104; bOpen.Left = 412; bOpen.Top = 538; bOpen.Enabled = false;
        var bClose = MakeButton("닫기", null, 0); bClose.AutoSize = false; bClose.Width = 104; bClose.Left = 524; bClose.Top = 538;

        f.Controls.AddRange(new Control[] { title, lb, bAdd, bDel, bClr, lblEnc, rBom, rUtf, rAnsi, chkSame, tbDir, bDir, tbLog, pb, bGo, bStop, bOpen, bClose });
        f.CancelButton = bClose;

        static bool Ok(string p) { var e = Path.GetExtension(p).ToLowerInvariant(); return e == ".xls" || e == ".xlsx" || e == ".csv" || e == ".txt"; }
        void AddFiles(IEnumerable<string> files)
        {
            foreach (var p in files.Where(x => File.Exists(x) && Ok(x)).OrderBy(x => x, StringComparer.OrdinalIgnoreCase))
                if (!lb.Items.Cast<string>().Contains(p, StringComparer.OrdinalIgnoreCase)) lb.Items.Add(p);
        }
        void Log(string s) { tbLog.AppendText(s + "\r\n"); }

        bAdd.Click += (_, _) =>
        {
            using var d = new OpenFileDialog { Filter = "엑셀/CSV (*.xls;*.xlsx;*.csv;*.txt)|*.xls;*.xlsx;*.csv;*.txt|모든 파일|*.*", Multiselect = true, Title = "CSV 로 바꿀 파일 선택" };
            if (d.ShowDialog(f) == DialogResult.OK) AddFiles(d.FileNames);
        };
        bDel.Click += (_, _) => { foreach (var o in lb.SelectedItems.Cast<object>().ToList()) lb.Items.Remove(o); };
        bClr.Click += (_, _) => lb.Items.Clear();
        chkSame.CheckedChanged += (_, _) => { tbDir.Enabled = bDir.Enabled = !chkSame.Checked; };
        bDir.Click += (_, _) => { using var d = new FolderBrowserDialog { Description = "CSV 를 저장할 폴더" }; if (d.ShowDialog(f) == DialogResult.OK) tbDir.Text = d.SelectedPath; };

        DragEventHandler enter = (_, e) => e.Effect = e.Data != null && e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        DragEventHandler drop = (_, e) => { if (e.Data?.GetData(DataFormats.FileDrop) is string[] fl) AddFiles(fl.SelectMany(x => Directory.Exists(x) ? Directory.GetFiles(x) : new[] { x })); };
        lb.DragEnter += enter; lb.DragDrop += drop; f.DragEnter += enter; f.DragDrop += drop;

        CancellationTokenSource cts = null;
        string lastOut = null;
        bool running = false;
        bGo.Click += async (_, _) =>
        {
            if (lb.Items.Count == 0) { MessageBox.Show(f, "변환할 파일을 먼저 추가하세요.\n(창에 파일을 끌어다 놓아도 됩니다)", "CSV 변환"); return; }
            string outDir = chkSame.Checked ? null : tbDir.Text.Trim();
            if (!chkSame.Checked)
            {
                if (outDir == "") { MessageBox.Show(f, "저장 폴더를 고르세요.", "CSV 변환"); return; }
                try { Directory.CreateDirectory(outDir); } catch (Exception ex) { MessageBox.Show(f, "저장 폴더를 만들 수 없습니다.\n" + ex.Message); return; }
            }
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            Encoding enc = rBom.Checked ? new UTF8Encoding(true) : rUtf.Checked ? new UTF8Encoding(false) : Encoding.GetEncoding(949);
            var files = lb.Items.Cast<string>().ToList();
            running = true; cts = new CancellationTokenSource();
            bGo.Enabled = bAdd.Enabled = bDel.Enabled = bClr.Enabled = false; bStop.Enabled = true; bOpen.Enabled = false; pb.Visible = true; tbLog.Clear();
            var prog = new Progress<string>(s => { f.Text = "엑셀 → CSV 변환 — " + s; });
            int ok = 0, fail = 0; long total = 0;
            try
            {
                foreach (var src in files)
                {
                    if (cts.IsCancellationRequested) break;
                    string dst = CsvConverter.UniquePath(src, outDir);
                    Log("▶ " + Path.GetFileName(src));
                    try
                    {
                        long n = await Task.Run(() => CsvConverter.ConvertFile(src, dst, enc, prog, cts.Token));
                        ok++; total += n; lastOut = dst;
                        Log("   ✔ " + Path.GetFileName(dst) + "  (" + n.ToString("N0") + "행)");
                    }
                    catch (OperationCanceledException) { Log("   ■ 중지됨"); break; }
                    catch (Exception ex) { fail++; Log("   ✖ 실패: " + ex.Message); }
                }
            }
            finally
            {
                running = false; pb.Visible = false; bStop.Enabled = false; bGo.Enabled = bAdd.Enabled = bDel.Enabled = bClr.Enabled = true;
                f.Text = "엑셀 → CSV 변환";
                Log($"\r\n완료: 성공 {ok}개 / 실패 {fail}개 / 합계 {total:N0}행");
                bOpen.Enabled = lastOut != null;
            }
        };
        bStop.Click += (_, _) => cts?.Cancel();
        bOpen.Click += (_, _) => { if (lastOut != null && File.Exists(lastOut)) Process.Start("explorer.exe", "/select,\"" + lastOut + "\""); };
        bClose.Click += (_, _) => f.Close();
        f.FormClosing += (_, e) => { if (running) { cts?.Cancel(); e.Cancel = true; } };
        f.ShowDialog(this);
    }
}
