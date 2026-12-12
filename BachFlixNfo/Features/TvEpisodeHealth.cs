using Newtonsoft.Json;
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace BachFlixNfo.Features
{
    // The saved result for one exact version (path + size + modified time) of an episode file.
    internal sealed class EpisodeHealthEntry
    {
        public string FullPath { get; set; }
        public string ShowKey { get; set; }
        public long SizeBytes { get; set; }
        public DateTime LastWriteTimeUtc { get; set; }
        public string Status { get; set; }      // OK, WARNING, BAD
        public string FirstError { get; set; }
        public string Checked { get; set; }     // local time; also identifies this result on the sheet
        public bool Ignored { get; set; }       // the user put an X in the sheet's Ignore column
        public bool Removed { get; set; }       // journal line that deletes the entry

        internal bool Matches(TvEpisodeFile file)
        {
            return SizeBytes == file.SizeBytes && LastWriteTimeUtc == file.LastWriteTimeUtc;
        }
        internal bool NeedsAttention { get { return Status == "BAD" && !Ignored; } }
        internal EpisodeHealthEntry Copy() { return (EpisodeHealthEntry)MemberwiseClone(); }
    }

    /// <summary>
    /// Append-only journal (one JSON object per line, the last line for a path wins), so every finished
    /// episode is on disk immediately and stopping a multi-day scan loses nothing.
    /// </summary>
    internal sealed class EpisodeHealthCache : IDisposable
    {
        private readonly string path;
        private readonly FileStream cacheLock;
        private readonly Dictionary<string, EpisodeHealthEntry> entries = new Dictionary<string, EpisodeHealthEntry>(StringComparer.OrdinalIgnoreCase);
        private readonly StreamWriter journal;

        internal EpisodeHealthCache(string path, Action<string> log)
        {
            this.path = Path.GetFullPath(path);
            Directory.CreateDirectory(Path.GetDirectoryName(this.path));
            cacheLock = new FileStream(this.path + ".lock", FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
            try
            {
                int unreadable = 0;
                if (File.Exists(this.path))
                    foreach (string line in File.ReadLines(this.path))
                    {
                        if (string.IsNullOrWhiteSpace(line)) continue;
                        EpisodeHealthEntry entry = null;
                        try { entry = JsonConvert.DeserializeObject<EpisodeHealthEntry>(line); } catch (JsonException) { }
                        if (entry == null || string.IsNullOrEmpty(entry.FullPath) || (!entry.Removed && string.IsNullOrEmpty(entry.Status))) { unreadable++; continue; }
                        if (entry.Removed) entries.Remove(entry.FullPath); else entries[entry.FullPath] = entry;
                    }
                // A crash can leave half a line; that one episode is just checked again.
                if (unreadable > 0) log("Ignored " + unreadable + " unreadable line(s) in the saved episode results.");
                Compact();
                journal = new StreamWriter(new FileStream(this.path, FileMode.Append, FileAccess.Write, FileShare.Read), new UTF8Encoding(false)) { AutoFlush = true };
            }
            catch { cacheLock.Dispose(); throw; }
        }

        internal IEnumerable<EpisodeHealthEntry> Entries { get { return entries.Values; } }
        internal EpisodeHealthEntry Get(string fullPath)
        {
            EpisodeHealthEntry entry;
            return entries.TryGetValue(fullPath, out entry) ? entry : null;
        }
        // Null unless the saved result is for exactly this version of the file.
        internal EpisodeHealthEntry Current(TvEpisodeFile file)
        {
            var entry = Get(file.FullPath);
            return entry != null && entry.Matches(file) ? entry : null;
        }
        internal void Put(EpisodeHealthEntry entry)
        {
            entries[entry.FullPath] = entry;
            journal.WriteLine(JsonConvert.SerializeObject(entry));
        }
        internal void Remove(string fullPath)
        {
            if (entries.Remove(fullPath))
                journal.WriteLine(JsonConvert.SerializeObject(new EpisodeHealthEntry { FullPath = fullPath, Removed = true }));
        }
        private void Compact()
        {
            string temporary = path + ".tmp";
            File.WriteAllLines(temporary, entries.Values.Select(e => JsonConvert.SerializeObject(e)), new UTF8Encoding(false));
            if (File.Exists(path)) File.Replace(temporary, path, null); else File.Move(temporary, path);
        }
        public void Dispose()
        {
            journal.Dispose();
            cacheLock.Dispose();
        }
    }

    // One DB show and the episode files found for it. Only shows whose folders could all be listed are used.
    internal sealed class EpisodeHealthShow
    {
        internal TvMediaShow Show;
        internal string RecordSource = "";
        internal List<TvEpisodeFile> Files = new List<TvEpisodeFile>();
        // Rows can move while a long scan runs, so the sheet row is looked up again by this before each write.
        internal static string Identity(TvMediaShow show) { return show.Key + "|" + show.Locations; }
    }

    internal sealed class EpisodeHealthJob
    {
        internal EpisodeHealthShow Show;
        internal TvEpisodeFile File;
    }

    internal sealed class EpisodeHealthOutcome
    {
        internal EpisodeHealthJob Job;
        internal EpisodeHealthEntry Entry;   // null when the check could not be completed
        internal string Error;
        internal TimeSpan Elapsed;
    }

    // One row of the "TV Episode Health" sheet.
    internal sealed class EpisodeHealthSheetRow
    {
        internal int SheetRow;
        internal string Ignore = "", Checked = "", FullPath = "";
    }

    internal sealed class EpisodeHealthSheetPlan
    {
        internal readonly List<EpisodeHealthEntry> Add = new List<EpisodeHealthEntry>();
        internal readonly List<int> DeleteRows = new List<int>();
        internal readonly List<EpisodeHealthEntry> IgnoreChanged = new List<EpisodeHealthEntry>();
    }

    // What to scan and what the sheet should say. No Google or direct disk access, so it can all be tested.
    internal static class TvEpisodeHealth
    {
        private const int MaxListed = 40;
        private static readonly Regex Code = new Regex(@"s\d{1,3}[\s._-]*e\d{1,4}(?:[\s._-]*e\d{1,4})*", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // Blank = everything, a number = files modified in the last N days,
        // anything else = part of a show name or of its Record Source.
        internal static int? FilterDays(string filter)
        {
            int days;
            return int.TryParse((filter ?? "").Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out days) && days > 0 && days < 100000 ? days : (int?)null;
        }

        // A file or folder typed or dragged in ("Z:\TV\Show\Season 1", \\server\..., quotes allowed). Null for any other filter.
        internal static string FilterPath(string filter)
        {
            string path = (filter ?? "").Trim().Trim('"').Trim();
            bool drive = path.Length >= 3 && char.IsLetter(path[0]) && path[1] == ':' && (path[2] == '\\' || path[2] == '/');
            bool unc = path.StartsWith(@"\\", StringComparison.Ordinal) && path.Length > 2;
            return drive || unc ? path : null;
        }

        // True when path is folder itself or anything inside it.
        internal static bool IsUnder(string path, string folder)
        {
            path = (path ?? "").TrimEnd('\\', '/');
            folder = (folder ?? "").TrimEnd('\\', '/');
            return folder.Length > 0 && (path.Equals(folder, StringComparison.OrdinalIgnoreCase) ||
                path.StartsWith(folder + "\\", StringComparison.OrdinalIgnoreCase));
        }

        // The show's folders hold the target, or the target holds one of them (a whole drive or TV Shows folder).
        internal static bool ShowOverlaps(IEnumerable<string> showFolders, string target)
        {
            return showFolders.Any(f => IsUnder(target, f) || IsUnder(f, target));
        }

        internal static bool ShowMatches(TvMediaShow show, string recordSource, string filter)
        {
            filter = (filter ?? "").Trim();
            if (filter.Length == 0 || FilterDays(filter).HasValue) return true;
            return (show.Title ?? "").IndexOf(filter, StringComparison.OrdinalIgnoreCase) >= 0 ||
                (recordSource ?? "").IndexOf(filter, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        // Brings saved results in line with what is on disk: carries a result over to a renamed/moved file
        // (same show, size and modified time, old path gone) and forgets deleted files.
        internal static int Reconcile(IList<EpisodeHealthShow> shows, EpisodeHealthCache cache, Func<string, bool> isGone)
        {
            var onDisk = new HashSet<string>(shows.SelectMany(s => s.Files).Select(f => f.FullPath), StringComparer.OrdinalIgnoreCase);
            var keys = new HashSet<string>(shows.Select(s => s.Show.Key), StringComparer.OrdinalIgnoreCase);
            // A second DB row for the same show may not have been listed, so "not listed" alone doesn't mean gone.
            var missing = cache.Entries.Where(e => keys.Contains(e.ShowKey ?? "") && !onDisk.Contains(e.FullPath) && isGone(e.FullPath)).ToList();
            int renamed = 0;
            foreach (var show in shows)
            {
                var candidates = missing.Where(e => string.Equals(e.ShowKey, show.Show.Key, StringComparison.OrdinalIgnoreCase)).ToList();
                if (candidates.Count == 0) continue;
                foreach (var file in show.Files.Where(f => cache.Get(f.FullPath) == null))
                {
                    var same = candidates.Where(e => e.Matches(file)).ToList();
                    if (same.Count != 1) continue;
                    var entry = same[0].Copy();
                    entry.FullPath = file.FullPath;
                    cache.Put(entry);
                    candidates.Remove(same[0]);
                    renamed++;
                }
            }
            foreach (var entry in missing) cache.Remove(entry.FullPath);
            return renamed;
        }

        // Newest files first: a recent recording is the one that can still be replaced.
        // With onlyUnder (a chosen file or folder) everything in it is checked again, even if already checked.
        internal static List<EpisodeHealthJob> Queue(IEnumerable<EpisodeHealthShow> shows, EpisodeHealthCache cache, int? days, DateTime nowUtc, string onlyUnder = null)
        {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            return shows.SelectMany(s => s.Files.Select(f => new EpisodeHealthJob { Show = s, File = f }))
                .Where(j => seen.Add(j.File.FullPath))
                .Where(j => onlyUnder != null ? IsUnder(j.File.FullPath, onlyUnder) : cache.Current(j.File) == null)
                .Where(j => !days.HasValue || j.File.LastWriteTimeUtc >= nowUtc.AddDays(-days.Value))
                .OrderByDescending(j => j.File.LastWriteTimeUtc)
                .ThenBy(j => j.File.FullPath, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        internal static string EpisodeCode(string path)
        {
            string name = Path.GetFileNameWithoutExtension(path);
            var match = Code.Match(name);
            return match.Success ? match.Value.ToUpperInvariant() : name;
        }

        // DB "File Health" cell. Blank means nothing wrong so far, but not every episode has been checked yet.
        internal static string CellText(EpisodeHealthShow show, EpisodeHealthCache cache)
        {
            var results = show.Files.Select(f => cache.Current(f)).ToList();
            var bad = results.Where(e => e != null && e.NeedsAttention).ToList();
            if (bad.Count > 0) return "BAD: " + List(bad);
            if (results.Count == 0 || results.Any(e => e == null)) return "";
            var warnings = results.Where(e => e.Status == "WARNING").ToList();
            return warnings.Count > 0 ? "WARNING: " + List(warnings) : "OK";
        }

        private static string List(List<EpisodeHealthEntry> entries)
        {
            var codes = entries.Select(e => EpisodeCode(e.FullPath)).Distinct().OrderBy(c => c, StringComparer.OrdinalIgnoreCase).ToList();
            return string.Join(", ", codes.Take(MaxListed)) + (codes.Count > MaxListed ? ", +" + (codes.Count - MaxListed) + " more" : "");
        }

        // Only cells this option could have written are replaced; a hand-typed note or a formula is left alone.
        internal static bool CanReplaceCell(string current)
        {
            current = (current ?? "").Trim();
            return current == "" || current == "OK" || current.StartsWith("BAD", StringComparison.Ordinal) || current.StartsWith("WARNING", StringComparison.Ordinal);
        }

        internal static EpisodeHealthSheetPlan PlanSheet(IList<EpisodeHealthShow> shows, EpisodeHealthCache cache,
            IList<EpisodeHealthSheetRow> rows, Func<string, bool> isGone)
        {
            var plan = new EpisodeHealthSheetPlan();
            var files = new Dictionary<string, TvEpisodeFile>(StringComparer.OrdinalIgnoreCase);
            foreach (var file in shows.SelectMany(s => s.Files)) files[file.FullPath] = file;
            var listed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var row in rows)
            {
                TvEpisodeFile file;
                if (!files.TryGetValue(row.FullPath, out file))
                {
                    if (isGone(row.FullPath)) plan.DeleteRows.Add(row.SheetRow);
                    continue;
                }
                var entry = cache.Current(file);
                if (entry == null) continue;   // replaced but not checked yet
                if (entry.Status != "BAD" || entry.Checked != row.Checked || !listed.Add(row.FullPath)) { plan.DeleteRows.Add(row.SheetRow); continue; }
                bool ignored = row.Ignore.Trim().Length > 0;
                if (entry.Ignored != ignored)
                {
                    var changed = entry.Copy();
                    changed.Ignored = ignored;
                    plan.IgnoreChanged.Add(changed);
                }
            }
            plan.Add.AddRange(files.Values.Select(f => cache.Current(f))
                .Where(e => e != null && e.Status == "BAD" && !listed.Contains(e.FullPath))
                .OrderBy(e => e.FullPath, StringComparer.OrdinalIgnoreCase));
            return plan;
        }

        // First meaningful FFmpeg line, without the "[h264 @ 000001f2...]" prefix.
        internal static string FirstError(VideoHealthCheck.VideoHealthResult result)
        {
            var lines = (result.Errors ?? "").Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            string line = lines.FirstOrDefault(l => result.MatchedBadPatterns.Any(p => l.IndexOf(p, StringComparison.OrdinalIgnoreCase) >= 0))
                ?? lines.FirstOrDefault() ?? "";
            line = Regex.Replace(line, @"^(\[[^\]]*\]\s*)+", "").Trim();
            if (line.Length > 200) line = line.Substring(0, 200);
            if (line.Length == 0 && result.ExitCode != 0) line = "FFmpeg exit code " + result.ExitCode;
            return lines.Length > 1 ? line + " (" + lines.Length + " error lines)" : line;
        }
    }

    /// <summary>Checks queued episodes a few at a time. Results are delivered on the caller's thread.</summary>
    internal sealed class TvEpisodeHealthScanner
    {
        private readonly ITvMediaFileSystem files;
        private readonly Func<string, CancellationToken, VideoHealthCheck.VideoHealthResult> analyze;
        private readonly Func<string, bool> shareAvailable;
        private readonly Action<string> log;
        private readonly TimeSpan retryDelay, shareDelay;

        internal TvEpisodeHealthScanner(ITvMediaFileSystem files, Func<string, CancellationToken, VideoHealthCheck.VideoHealthResult> analyze,
            Func<string, bool> shareAvailable, Action<string> log, TimeSpan retryDelay, TimeSpan shareDelay)
        {
            this.files = files; this.analyze = analyze; this.shareAvailable = shareAvailable;
            this.log = log; this.retryDelay = retryDelay; this.shareDelay = shareDelay;
        }

        internal void Run(IEnumerable<EpisodeHealthJob> jobs, int workers, Action<EpisodeHealthOutcome> finished, CancellationToken cancellation)
        {
            var queue = new ConcurrentQueue<EpisodeHealthJob>(jobs);
            using (var stop = CancellationTokenSource.CreateLinkedTokenSource(cancellation))
            using (var outcomes = new BlockingCollection<EpisodeHealthOutcome>())
            {
                var tasks = Enumerable.Range(0, workers).Select(_ => Task.Factory.StartNew(() =>
                {
                    try
                    {
                        EpisodeHealthJob job;
                        while (!stop.IsCancellationRequested && queue.TryDequeue(out job))
                        {
                            var timer = System.Diagnostics.Stopwatch.StartNew();
                            var outcome = Check(job, stop.Token);
                            outcome.Elapsed = timer.Elapsed;
                            outcomes.Add(outcome);
                        }
                    }
                    catch (OperationCanceledException) { }
                    catch { stop.Cancel(); throw; }   // e.g. FFmpeg disappeared: stop the other workers too
                }, CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default)).ToArray();
                var completion = Task.WhenAll(tasks).ContinueWith(t => { outcomes.CompleteAdding(); t.GetAwaiter().GetResult(); }, TaskScheduler.Default);
                try { foreach (var outcome in outcomes.GetConsumingEnumerable()) finished(outcome); }
                finally
                {
                    stop.Cancel();   // if the caller failed, don't leave FFmpeg running behind it
                    Task.WaitAny(completion);
                }
                completion.GetAwaiter().GetResult();
            }
            cancellation.ThrowIfCancellationRequested();
        }

        private EpisodeHealthOutcome Check(EpisodeHealthJob job, CancellationToken cancellation)
        {
            for (int attempt = 0; ; attempt++)
            {
                try
                {
                    WaitForShare(job.File.FullPath, cancellation);
                    var before = files.Metadata(job.File.FullPath);   // the queue can be days old by now
                    var result = analyze(before.FullPath, cancellation);
                    if (result.Status == VideoHealthCheck.VideoHealthStatus.BAD)
                    {
                        // A network hiccup can look just like damage, so BAD has to happen twice.
                        Pause(retryDelay, cancellation);
                        WaitForShare(before.FullPath, cancellation);
                        result = analyze(before.FullPath, cancellation);
                    }
                    if (CouldNotOpen(result)) throw new IOException(TvEpisodeHealth.FirstError(result));
                    var after = files.Metadata(before.FullPath);
                    if (after.SizeBytes != before.SizeBytes || after.LastWriteTimeUtc != before.LastWriteTimeUtc)
                        throw new IOException("The file changed while it was being checked.");
                    job.File.SizeBytes = before.SizeBytes;
                    job.File.LastWriteTimeUtc = before.LastWriteTimeUtc;
                    return new EpisodeHealthOutcome
                    {
                        Job = job,
                        Entry = new EpisodeHealthEntry
                        {
                            FullPath = job.File.FullPath, ShowKey = job.Show.Show.Key,
                            SizeBytes = before.SizeBytes, LastWriteTimeUtc = before.LastWriteTimeUtc,
                            Status = result.Status.ToString(),
                            FirstError = result.Status == VideoHealthCheck.VideoHealthStatus.OK ? "" : TvEpisodeHealth.FirstError(result),
                            Checked = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture)
                        }
                    };
                }
                catch (OperationCanceledException) { throw; }
                catch (System.ComponentModel.Win32Exception) { throw; }   // FFmpeg itself can't start: stop the scan
                catch (Exception ex)
                {
                    // Never saved as BAD: an unreadable file says nothing about the recording. Retried next run.
                    if (attempt > 0) return new EpisodeHealthOutcome { Job = job, Error = ex.Message };
                    Pause(retryDelay, cancellation);
                }
            }
        }

        private static bool CouldNotOpen(VideoHealthCheck.VideoHealthResult result)
        {
            return result.Status == VideoHealthCheck.VideoHealthStatus.BAD &&
                (result.Errors.IndexOf("permission denied", StringComparison.OrdinalIgnoreCase) >= 0 ||
                 result.Errors.IndexOf("no such file or directory", StringComparison.OrdinalIgnoreCase) >= 0);
        }

        private static void Pause(TimeSpan delay, CancellationToken cancellation)
        {
            cancellation.WaitHandle.WaitOne(delay);
            cancellation.ThrowIfCancellationRequested();
        }

        // A server reboot during a multi-day scan pauses it instead of failing thousands of episodes.
        private void WaitForShare(string path, CancellationToken cancellation)
        {
            string root = Path.GetPathRoot(path);
            if (shareAvailable(root)) return;
            log("  Can't reach " + root + ". Paused; checking again every minute.");
            do Pause(shareDelay, cancellation); while (!shareAvailable(root));
            log("  " + root + " is back. Continuing.");
        }
    }

    /// One live line under the 57t log showing how far each running FFmpeg check has got,
    /// so a long episode doesn't look like a hang. Log lines clear it and it redraws every second.
    /// </summary>
    internal sealed class EpisodeHealthProgress : IDisposable
    {
        private sealed class Running
        {
            internal string Label;
            internal double? Duration;
            internal long PositionMs;
        }

        private readonly object gate;
        private readonly Func<string> counts;
        private readonly List<Running> running = new List<Running>();
        private readonly Timer ticker;
        private readonly Stopwatch sincePlain = Stopwatch.StartNew();
        private bool interactive = !Console.IsOutputRedirected;
        private bool shown, disposed;

        /// <param name="gate">The lock the log writes under, so the line and log text never interleave.</param>
        /// <param name="counts">Short "done/total" text put in front of the line.</param>
        internal EpisodeHealthProgress(object gate, Func<string> counts)
        {
            this.gate = gate;
            this.counts = counts;
            ticker = new Timer(_ => Draw(), null, 1000, 1000);
        }

        internal VideoHealthCheck.VideoHealthResult Analyze(string path, CancellationToken cancellation)
        {
            var item = new Running { Label = Label(path), Duration = FfmpegHealthProgress.ReadDuration(path) };
            lock (gate) running.Add(item);
            try
            {
                return VideoHealthCheck.AnalyzeVideoFileQuietly(path, cancellation,
                    seconds => Interlocked.Exchange(ref item.PositionMs, (long)(seconds * 1000)));
            }
            finally { lock (gate) running.Remove(item); }
        }

        /// <summary>Call under the gate before writing a log line.</summary>
        internal void Clear()
        {
            if (!shown) return;
            shown = false;
            try
            {
                int width = Math.Max(1, Console.BufferWidth - 1);
                Console.Write("\r" + new string(' ', width) + "\r");
            }
            catch (IOException) { interactive = false; }
        }

        /// <summary>Call under the gate after writing a log line.</summary>
        internal void Redraw()
        {
            if (disposed || running.Count == 0) return;
            if (!interactive)
            {
                // A redirected log gets a plain line every minute instead.
                if (sincePlain.Elapsed.TotalSeconds < 60) return;
                sincePlain.Restart();
                Console.WriteLine(Text());
                return;
            }
            ConsoleColor original = Console.ForegroundColor;
            try
            {
                int width = Math.Max(1, Console.BufferWidth - 1);
                string text = Text();
                if (text.Length > width) text = text.Substring(0, width);
                Console.ForegroundColor = ConsoleColor.DarkCyan;
                Console.Write("\r" + text.PadRight(width) + "\r");
                shown = true;
            }
            catch (IOException) { interactive = false; }
            finally { Console.ForegroundColor = original; }
        }

        private void Draw()
        {
            lock (gate) { Clear(); Redraw(); }
        }

        private string Text()
        {
            var parts = running.Select(r => Part(r.Label, r.Duration, Interlocked.Read(ref r.PositionMs) / 1000.0)).ToList();
            return Line(counts(), parts);
        }

        internal static string Line(string counts, IList<string> parts)
        {
            return "  " + counts + " Checking: " + string.Join(" | ", parts);
        }

        internal static string Part(string label, double? duration, double position)
        {
            if (duration.HasValue && duration.Value > 0)
                return label + " " + Math.Min(99, (int)(100 * position / duration.Value)) + "%";
            var time = TimeSpan.FromSeconds(Math.Max(0, position));
            return label + " " + (int)time.TotalMinutes + "m" + time.Seconds.ToString("00") + "s read";
        }

        /// <summary>"Best Medicine (2026) - S02E09 - The Song.mkv" becomes "Best Medicine (2026) - S02E09".</summary>
        internal static string Label(string path)
        {
            string name = Path.GetFileNameWithoutExtension(path);
            string code = TvEpisodeHealth.EpisodeCode(path);
            int at = name.IndexOf(code, StringComparison.OrdinalIgnoreCase);
            if (code != name && at >= 0) return name.Substring(0, at + code.Length);
            return name.Length > 40 ? name.Substring(0, 40) : name;
        }

        public void Dispose()
        {
            lock (gate)
            {
                disposed = true;
                Clear();
            }
            using (var stopped = new ManualResetEvent(false))
                if (ticker.Dispose(stopped)) stopped.WaitOne();
        }
    }
}
