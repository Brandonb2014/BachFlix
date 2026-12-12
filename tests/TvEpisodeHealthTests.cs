using BachFlixNfo.Features;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading;

// No real media paths, network shares, Google credentials or Sheets calls.
internal static class TvEpisodeHealthTests
{
    private static int passed;
    private static readonly DateTime Stamp = new DateTime(2026, 11, 1, 0, 0, 0, DateTimeKind.Utc);
    private const string Folder = @"\\FAKE\TV\TV Shows\Show (2020)";
    private static string root;
    private static void Check(bool condition, string message = "Assertion failed") { if (!condition) throw new Exception(message); }
    private static void Test(string name, Action action) { action(); passed++; Console.WriteLine("PASS " + name); }
    private static void Fails<T>(Action action) where T : Exception
    { try { action(); } catch (T) { return; } throw new Exception("Expected " + typeof(T).Name); }

    private sealed class FakeFiles : ITvMediaFileSystem
    {
        internal readonly Dictionary<string, TvEpisodeFile> All = new Dictionary<string, TvEpisodeFile>(StringComparer.OrdinalIgnoreCase);
        public string CanonicalPath(string path) { return path; }
        public IList<string> Directories(string path) { return new string[0]; }
        public IList<string> Files(string path) { return All.Keys.ToArray(); }
        public TvEpisodeFile Metadata(string path)
        {
            TvEpisodeFile file;
            lock (All) if (!All.TryGetValue(path, out file)) throw new FileNotFoundException("missing " + path);
            return new TvEpisodeFile { FullPath = file.FullPath, SizeBytes = file.SizeBytes, LastWriteTimeUtc = file.LastWriteTimeUtc };
        }
    }

    private static TvEpisodeFile File_(string name, long size = 100, int day = 0)
    { return new TvEpisodeFile { FullPath = Path.Combine(Folder, name), SizeBytes = size, LastWriteTimeUtc = Stamp.AddDays(day) }; }
    private static EpisodeHealthShow Show(params TvEpisodeFile[] files)
    {
        return new EpisodeHealthShow { RecordSource = "Hulu", Files = files.ToList(),
            Show = new TvMediaShow { Row = 3, CleanName = "Show", NameWithYear = "Show (2020)", TvdbId = "42", Locations = Folder } };
    }
    private static EpisodeHealthEntry Entry(TvEpisodeFile f, string status, string at = "t1")
    { return new EpisodeHealthEntry { FullPath = f.FullPath, ShowKey = "tvdb:42", SizeBytes = f.SizeBytes, LastWriteTimeUtc = f.LastWriteTimeUtc, Status = status, Checked = at, FirstError = "x" }; }
    private static string NewCachePath() { return Path.Combine(root, Guid.NewGuid().ToString("N") + ".jsonl"); }
    private static EpisodeHealthCache Cache(params EpisodeHealthEntry[] entries)
    { var c = new EpisodeHealthCache(NewCachePath(), m => { }); foreach (var e in entries) c.Put(e); return c; }
    private static VideoHealthCheck.VideoHealthResult Result(VideoHealthCheck.VideoHealthStatus status, string errors = "")
    { return new VideoHealthCheck.VideoHealthResult { Status = status, Errors = errors }; }
    private static readonly VideoHealthCheck.VideoHealthResult Ok = Result(VideoHealthCheck.VideoHealthStatus.OK);
    private static readonly VideoHealthCheck.VideoHealthResult Bad = Result(VideoHealthCheck.VideoHealthStatus.BAD, "[h264 @ 0001] error while decoding MB 1 2");

    private static List<EpisodeHealthOutcome> Scan(EpisodeHealthShow show, Func<string, CancellationToken, VideoHealthCheck.VideoHealthResult> analyze,
        FakeFiles files = null, Func<string, bool> share = null, int workers = 1, CancellationToken token = default(CancellationToken), List<string> logs = null)
    {
        if (files == null) { files = new FakeFiles(); foreach (var f in show.Files) files.All[f.FullPath] = File_(Path.GetFileName(f.FullPath), f.SizeBytes, (int)(f.LastWriteTimeUtc - Stamp).TotalDays); }
        var outcomes = new List<EpisodeHealthOutcome>();
        int caller = Thread.CurrentThread.ManagedThreadId;
        new TvEpisodeHealthScanner(files, analyze, share ?? (r => true), m => { if (logs != null) lock (logs) logs.Add(m); }, TimeSpan.Zero, TimeSpan.Zero)
            .Run(show.Files.Select(f => new EpisodeHealthJob { Show = show, File = f }), workers,
                o => { Check(Thread.CurrentThread.ManagedThreadId == caller, "Results must arrive on the caller's thread"); outcomes.Add(o); }, token);
        return outcomes;
    }

    private static void Ffmpeg(string arguments)
    {
        using (var p = Process.Start(new ProcessStartInfo { FileName = "ffmpeg", Arguments = arguments, UseShellExecute = false, CreateNoWindow = true }))
        { p.WaitForExit(); Check(p.ExitCode == 0, "Fixture generation failed"); }
    }

    public static int Main()
    {
        root = Path.Combine(Path.GetTempPath(), "BachFlixEpisodeHealthTests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            TvEpisodeFile a = File_("Show - S01E01 - A.mkv"), b = File_("Show - S01E02 - B.mkv", 200, 1), c = File_("Show - S01E03 - C.mkv", 300, 2);

            Test("Unchanged files are skipped; changed size or time is checked again; newest first", () => {
                using (var cache = Cache(Entry(a, "OK"), Entry(b, "BAD"), Entry(c, "OK")))
                {
                    Check(TvEpisodeHealth.Queue(new[] { Show(a, b, c) }, cache, null, Stamp).Count == 0);
                    var queue = TvEpisodeHealth.Queue(new[] { Show(File_("Show - S01E01 - A.mkv", 101), b, File_("Show - S01E03 - C.mkv", 300, 9), File_("Show - S01E04.mkv", 5, 4)) }, cache, null, Stamp);
                    Check(string.Join(",", queue.Select(j => TvEpisodeHealth.EpisodeCode(j.File.FullPath))) == "S01E03,S01E04,S01E01");
                }
            });
            Test("Day filter, show/source filter, shared file queued once", () => {
                using (var cache = Cache())
                {
                    Check(TvEpisodeHealth.Queue(new[] { Show(a, b, c), Show(c) }, cache, 1, Stamp.AddDays(2)).Count == 2);
                    Check(TvEpisodeHealth.FilterDays("30") == 30 && TvEpisodeHealth.FilterDays("Hulu") == null && TvEpisodeHealth.FilterDays("") == null);
                    var show = Show().Show;
                    Check(TvEpisodeHealth.ShowMatches(show, "Hulu, Prime", "hulu") && TvEpisodeHealth.ShowMatches(show, "", "show (20") && !TvEpisodeHealth.ShowMatches(show, "Prime", "hulu") && TvEpisodeHealth.ShowMatches(show, "", "7"));
                }
            });
            Test("A file or folder path checks only what is in it, again", () => {
                Check(TvEpisodeHealth.FilterPath("\"Z:\\TV\\Show (2020)\\Season 1\"") == @"Z:\TV\Show (2020)\Season 1");
                Check(TvEpisodeHealth.FilterPath(@"\\FAKE\TV") == @"\\FAKE\TV");
                Check(TvEpisodeHealth.FilterPath("Hulu") == null && TvEpisodeHealth.FilterPath("30") == null && TvEpisodeHealth.FilterPath("") == null && TvEpisodeHealth.FilterPath("C:") == null);
                Check(TvEpisodeHealth.IsUnder(Folder + @"\Season 1\x.mkv", Folder + @"\Season 1\") && TvEpisodeHealth.IsUnder(Folder, Folder));
                Check(!TvEpisodeHealth.IsUnder(Folder + @"\Season 10\x.mkv", Folder + @"\Season 1"));
                Check(TvEpisodeHealth.ShowOverlaps(new[] { Folder }, Folder + @"\Season 1") && TvEpisodeHealth.ShowOverlaps(new[] { Folder }, @"\\FAKE\TV"));
                Check(!TvEpisodeHealth.ShowOverlaps(new[] { Folder }, Folder + " Extra") && !TvEpisodeHealth.ShowOverlaps(new[] { @"\\FAKE\TV\TV Shows\Other" }, Folder));
                TvEpisodeFile s1 = File_(@"Season 1\Show - S01E01.mkv"), s2a = File_(@"Season 2\Show - S02E01.mkv", 100, 1), s2b = File_(@"Season 2\Show - S02E02.mkv", 100, 2);
                using (var cache = Cache(Entry(s1, "OK"), Entry(s2a, "OK"), Entry(s2b, "BAD")))
                {
                    var season = TvEpisodeHealth.Queue(new[] { Show(s1, s2a, s2b) }, cache, null, Stamp, Path.Combine(Folder, "Season 2"));
                    Check(string.Join(",", season.Select(j => TvEpisodeHealth.EpisodeCode(j.File.FullPath))) == "S02E02,S02E01");
                    Check(TvEpisodeHealth.Queue(new[] { Show(s1, s2a, s2b) }, cache, null, Stamp, s1.FullPath).Single().File == s1);
                }
            });
            Test("Results survive a restart, a half-written line and deletions", () => {
                string path = NewCachePath();
                using (var cache = new EpisodeHealthCache(path, m => { })) { cache.Put(Entry(a, "BAD")); cache.Put(Entry(a, "OK")); cache.Put(Entry(b, "BAD")); cache.Remove(b.FullPath); }
                File.AppendAllText(path, "{\"FullPath\":\"\\\\\\\\FAKE");
                var logs = new List<string>();
                using (var cache = new EpisodeHealthCache(path, logs.Add))
                {
                    Check(cache.Current(a).Status == "OK" && cache.Get(b.FullPath) == null && logs.Count == 1);
                    cache.Put(Entry(c, "OK"));
                    Fails<IOException>(() => new EpisodeHealthCache(path, m => { }));   // only one scan at a time
                }
                using (var cache = new EpisodeHealthCache(path, m => { throw new Exception(m); })) Check(cache.Current(c) != null && cache.Current(a) != null);
            });
            Test("Renamed file keeps its result; deleted file is forgotten; unreachable file is kept", () => {
                var old = File_("Old name S01E01.mkv");
                var unreachable = new TvEpisodeFile { FullPath = @"\\OFFLINE\x\Show S01E09.mkv", SizeBytes = 9, LastWriteTimeUtc = Stamp };
                using (var cache = Cache(Entry(old, "BAD"), Entry(b, "OK"), Entry(unreachable, "OK")))
                {
                    Check(TvEpisodeHealth.Reconcile(new[] { Show(a) }, cache, p => !p.StartsWith(@"\\OFFLINE")) == 1);
                    Check(cache.Current(a).Status == "BAD" && cache.Get(old.FullPath) == null && cache.Get(b.FullPath) == null && cache.Get(unreachable.FullPath) != null);
                }
            });
            Test("DB cell: BAD list, blank until complete, WARNING, OK, ignored", () => {
                using (var cache = Cache(Entry(a, "OK"), Entry(c, "BAD")))
                {
                    Check(TvEpisodeHealth.CellText(Show(a, b, c), cache) == "BAD: S01E03");
                    Check(TvEpisodeHealth.CellText(Show(a, b), cache) == "" && TvEpisodeHealth.CellText(Show(), cache) == "" && TvEpisodeHealth.CellText(Show(a), cache) == "OK");
                    cache.Put(Entry(b, "BAD")); Check(TvEpisodeHealth.CellText(Show(c, b, a), cache) == "BAD: S01E02, S01E03");
                    cache.Put(Entry(b, "WARNING"));
                    var ignored = Entry(c, "BAD"); ignored.Ignored = true; cache.Put(ignored);
                    Check(TvEpisodeHealth.CellText(Show(a, b, c), cache) == "WARNING: S01E02");
                    Check(TvEpisodeHealth.CellText(Show(a, c), cache) == "OK");
                    Check(TvEpisodeHealth.CellText(Show(a, File_("Show - S01E03 - C.mkv", 999)), cache) == "", "A replaced file has no result yet");
                }
                Check(TvEpisodeHealth.CanReplaceCell("") && TvEpisodeHealth.CanReplaceCell("BAD: S01E01") && !TvEpisodeHealth.CanReplaceCell("=A1") && !TvEpisodeHealth.CanReplaceCell("my note"));
                Check(TvEpisodeHealth.EpisodeCode(@"x\Show - s01e01-e02 - T.mkv") == "S01E01-E02" && TvEpisodeHealth.EpisodeCode(@"x\Special.mkv") == "Special");
            });
            Test("Episode sheet: adds new, keeps existing, removes fixed/deleted, reads Ignore", () => {
                var gone = File_("gone S01E08.mkv"); var elsewhere = File_("filtered out S01E09.mkv");
                using (var cache = Cache(Entry(a, "OK"), Entry(b, "BAD", "t1"), Entry(c, "BAD", "t2")))
                {
                    Func<int, TvEpisodeFile, string, string, EpisodeHealthSheetRow> row = (n, f, at, x) => new EpisodeHealthSheetRow { SheetRow = n, FullPath = f.FullPath, Checked = at, Ignore = x };
                    var plan = TvEpisodeHealth.PlanSheet(new[] { Show(a, b, c) }, cache,
                        new[] { row(2, a, "t0", ""), row(3, b, "t1", "x"), row(4, b, "t1", ""), row(5, c, "t1", "x"), row(6, gone, "t1", ""), row(7, elsewhere, "t1", "") },
                        p => p == gone.FullPath);
                    Check(string.Join(",", plan.DeleteRows) == "2,4,5,6", string.Join(",", plan.DeleteRows));
                    Check(plan.IgnoreChanged.Single().FullPath == b.FullPath && plan.IgnoreChanged[0].Ignored);
                    Check(plan.Add.Single().FullPath == c.FullPath, "Re-recorded and bad again: fresh row without the X");
                }
            });
            Test("BAD must repeat; one-off failure is OK", () => {
                int calls = 0;
                Check(Scan(Show(a), (p, t) => ++calls == 1 ? Bad : Ok).Single().Entry.Status == "OK" && calls == 2);
                var bad = Scan(Show(a), (p, t) => Bad).Single().Entry;
                Check(bad.Status == "BAD" && bad.FirstError == "error while decoding MB 1 2" && bad.ShowKey == "tvdb:42");
            });
            Test("Unreadable, changed or failing files are never marked BAD", () => {
                var o = Scan(Show(a), (p, t) => Result(VideoHealthCheck.VideoHealthStatus.BAD, "Error opening input: Permission denied")).Single();
                Check(o.Entry == null && o.Error.Contains("Permission denied"));
                Check(Scan(Show(a), (p, t) => { throw new TimeoutException("stall"); }).Single().Error == "stall");
                Check(Scan(Show(a), (p, t) => Ok, new FakeFiles()).Single().Entry == null);
                var files = new FakeFiles(); files.All[a.FullPath] = File_("Show - S01E01 - A.mkv");
                Check(Scan(Show(a), (p, t) => { files.All[p].SizeBytes++; return Ok; }, files).Single().Error.Contains("changed"));
            });
            Test("A lost server pauses the scan", () => {
                int asked = 0; var logs = new List<string>();
                Check(Scan(Show(a), (p, t) => Ok, null, r => { Check(r == @"\\FAKE\TV"); return ++asked > 3; }, 1, default(CancellationToken), logs).Single().Entry.Status == "OK" && logs.Count == 2);
            });
            Test("Several workers check every file once", () => {
                var files = Enumerable.Range(1, 60).Select(i => File_("S01E" + i + ".mkv")).ToArray(); int calls = 0;
                var outcomes = Scan(Show(files), (p, t) => { Interlocked.Increment(ref calls); Thread.Sleep(2); return Ok; }, null, null, 3);
                Check(calls == 60 && outcomes.Select(o => o.Entry.FullPath).Distinct().Count() == 60);
            });
            Test("Cancel and missing FFmpeg stop everything", () => {
                var files = Enumerable.Range(1, 60).Select(i => File_("S01E" + i + ".mkv")).ToArray(); int calls = 0;
                using (var cancel = new CancellationTokenSource())
                    Fails<OperationCanceledException>(() => Scan(Show(files), (p, t) => { if (Interlocked.Increment(ref calls) == 5) cancel.Cancel(); t.ThrowIfCancellationRequested(); return Ok; }, null, null, 3, cancel.Token));
                Check(calls < 10);
                calls = 0;
                Fails<System.ComponentModel.Win32Exception>(() => Scan(Show(files), (p, t) => { Interlocked.Increment(ref calls); throw new System.ComponentModel.Win32Exception(2); }, null, null, 3));
                Check(calls <= 3);
            });
            Test("Live progress line names each running episode", () => {
                Check(EpisodeHealthProgress.Label(@"\\S\TV\Best Medicine (2026) - S02E09 - The Song Good-Bye.mkv") == "Best Medicine (2026) - S02E09");
                Check(EpisodeHealthProgress.Label(@"\\S\TV\Special.mkv") == "Special");
                Check(EpisodeHealthProgress.Part("A - S01E01", 2400, 1080) == "A - S01E01 45%");
                Check(EpisodeHealthProgress.Part("A - S01E01", 2400, 2400) == "A - S01E01 99%");
                Check(EpisodeHealthProgress.Part("A - S01E01", null, 125) == "A - S01E01 2m05s read");
                Check(EpisodeHealthProgress.Line("[2/23 done]", new[] { "A 45%", "B 3%" }) == "  [2/23 done] Checking: A 45% | B 3%");
            });
            Test("Real FFmpeg: healthy, damaged, cut short, cancelled", () => {
                string good = Path.Combine(root, "good.mkv"), damaged = Path.Combine(root, "damaged.mkv"), cut = Path.Combine(root, "cut.mkv"), big = Path.Combine(root, "long.mkv");
                Ffmpeg("-v error -nostdin -f lavfi -i testsrc2=size=640x360:rate=24 -t 10 -c:v mpeg4 -b:v 2M \"" + good + "\"");
                byte[] data = File.ReadAllBytes(good);
                File.WriteAllBytes(cut, data.Take(data.Length / 2).ToArray());
                var random = new Random(1);
                for (int i = data.Length / 3; i < data.Length / 2; i += 50) data[i] = (byte)random.Next(256);
                File.WriteAllBytes(damaged, data);
                VideoHealthCheck.RequireFfmpeg();
                double reached = 0;
                Check(VideoHealthCheck.AnalyzeVideoFileQuietly(good, CancellationToken.None, s => reached = Math.Max(reached, s)).Status == VideoHealthCheck.VideoHealthStatus.OK);
                Check(reached > 9 && reached <= 10.1, "progress reached " + reached);
                double? length = FfmpegHealthProgress.ReadDuration(good);
                Check(length.HasValue && Math.Abs(length.Value - 10) < 0.5, "duration " + length);
                var bad = VideoHealthCheck.AnalyzeVideoFileQuietly(damaged, CancellationToken.None);
                Check(bad.Status == VideoHealthCheck.VideoHealthStatus.BAD && TvEpisodeHealth.FirstError(bad).Length > 0, bad.Status + " " + bad.Errors);
                var shortened = VideoHealthCheck.AnalyzeVideoFileQuietly(cut, CancellationToken.None);
                Check(shortened.Status == VideoHealthCheck.VideoHealthStatus.BAD, "cut: " + shortened.Status + " " + shortened.Errors);
                Ffmpeg("-v error -nostdin -f lavfi -i color=size=1920x1080:rate=60 -t 600 -c:v mpeg4 -threads 8 -b:v 100k \"" + big + "\"");
                using (var cancel = new CancellationTokenSource(300))
                {
                    var timer = Stopwatch.StartNew();
                    Fails<OperationCanceledException>(() => VideoHealthCheck.AnalyzeVideoFileQuietly(big, cancel.Token));
                    Check(timer.Elapsed.TotalSeconds < 3, "Cancel must kill FFmpeg");
                }
            });
            Console.WriteLine(passed + " TV episode health tests passed.");
            return 0;
        }
        catch (Exception ex) { Console.WriteLine("FAIL " + ex); return 1; }
        finally { Directory.Delete(root, true); }
    }
}
