using BachFlixNfo.Features;
using Google.Apis.Sheets.v4;
using Google.Apis.Sheets.v4.Data;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading;

namespace BachFlixNfo.Features
{
    /// <summary>Writes episode health to the DB "File Health" column and the "TV Episode Health" sheet.</summary>
    internal sealed class TvEpisodeHealthSheet
    {
        internal const string SheetName = "TV Episode Health";
        internal const string DbHeader = "File Health";
        private static readonly string[] Headers = { "Ignore", "Show", "Episode", "Record Source", "First Error", "File Date", "Checked", "Full Path" };
        private readonly SheetsService sheets;
        private readonly string spreadsheet;
        internal TvEpisodeHealthSheet(SheetsService sheets, string spreadsheet) { this.sheets = sheets; this.spreadsheet = spreadsheet; }

        // The share answers, but the file isn't there.
        internal static bool IsGone(string path)
        {
            try { return Directory.Exists(Path.GetPathRoot(path)) && !File.Exists(path); }
            catch (ArgumentException) { return false; }
        }

        internal static int DbColumn(IList<IList<object>> headers)
        {
            var found = headers[0].Select((h, i) => new { Name = Convert.ToString(h).Trim(), i }).Where(h => h.Name.Equals(DbHeader, StringComparison.OrdinalIgnoreCase)).ToList();
            if (found.Count > 1) throw new InvalidOperationException("Duplicate DB header: " + DbHeader);
            return found.Count == 1 ? found[0].i : -1;
        }

        internal void Read(out IList<IList<object>> headers, out IList<IList<object>> rows)
        {
            headers = sheets.Spreadsheets.Values.Get(spreadsheet, "DB!A2:2").Execute().Values;
            TvMediaSheet.ValidateHeaders(headers);
            rows = sheets.Spreadsheets.Values.Get(spreadsheet, "DB!A3:" + SheetHeaderMapping.ColumnLetter(headers[0].Count - 1)).Execute().Values
                ?? new List<IList<object>>();
        }

        internal string Sync(IList<EpisodeHealthShow> shows, EpisodeHealthCache cache)
        {
            string tab = SyncEpisodeSheet(shows, cache);   // first, because it reads the Ignore marks
            return SyncDb(shows, cache) + "; " + tab;
        }

        private string SyncDb(IList<EpisodeHealthShow> shows, EpisodeHealthCache cache)
        {
            // Rows and columns are looked up every time: the sheet can be sorted or edited during a long scan.
            IList<IList<object>> headers, rows;
            Read(out headers, out rows);
            int column = DbColumn(headers);
            if (column < 0) return "DB has no '" + DbHeader + "' column";
            string letter = SheetHeaderMapping.ColumnLetter(column);
            var request = sheets.Spreadsheets.Values.Get(spreadsheet, "DB!" + letter + "3:" + letter);
            request.ValueRenderOption = SpreadsheetsResource.ValuesResource.GetRequest.ValueRenderOptionEnum.FORMULA;
            var cells = request.Execute().Values ?? new List<IList<object>>();

            var byShow = new Dictionary<string, EpisodeHealthShow>(StringComparer.OrdinalIgnoreCase);
            foreach (var show in shows) byShow[EpisodeHealthShow.Identity(show.Show)] = show;
            var updates = new List<ValueRange>();
            foreach (var row in TvMediaSheet.ReadShows(headers, rows))
            {
                EpisodeHealthShow show;
                if (!byShow.TryGetValue(EpisodeHealthShow.Identity(row), out show)) continue;
                int i = row.Row - 3;
                string current = i < cells.Count && cells[i].Count > 0 ? Convert.ToString(cells[i][0]) : "";
                string value = TvEpisodeHealth.CellText(show, cache);
                if (current == value || !TvEpisodeHealth.CanReplaceCell(current)) continue;
                updates.Add(new ValueRange { Range = "DB!" + letter + row.Row, Values = new List<IList<object>> { new List<object> { value } } });
            }
            for (int i = 0; i < updates.Count; i += 500)
                sheets.Spreadsheets.Values.BatchUpdate(new BatchUpdateValuesRequest { ValueInputOption = "RAW", Data = updates.Skip(i).Take(500).ToList() }, spreadsheet).Execute();
            return updates.Count + " DB cell(s) updated";
        }

        private string SyncEpisodeSheet(IList<EpisodeHealthShow> shows, EpisodeHealthCache cache)
        {
            int sheetId = EnsureSheet();
            var values = sheets.Spreadsheets.Values.Get(spreadsheet, "'" + SheetName + "'!A1:Z").Execute().Values ?? new List<IList<object>>();
            var header = values.Count > 0 ? values[0].Select(v => Convert.ToString(v).Trim()).ToList() : new List<string>();
            foreach (string name in Headers)
                if (!header.Contains(name)) return "'" + SheetName + "' has no '" + name + "' column, so it was left alone";
            Func<IList<object>, string, string> cell = (row, name) => { int i = header.IndexOf(name); return i < row.Count ? Convert.ToString(row[i]).Trim() : ""; };
            var rows = new List<EpisodeHealthSheetRow>();
            for (int i = 1; i < values.Count; i++)
                if (cell(values[i], "Full Path").Length > 0)
                    rows.Add(new EpisodeHealthSheetRow { SheetRow = i + 1, Ignore = cell(values[i], "Ignore"), Checked = cell(values[i], "Checked"), FullPath = cell(values[i], "Full Path") });

            var plan = TvEpisodeHealth.PlanSheet(shows, cache, rows, IsGone);
            foreach (var entry in plan.IgnoreChanged) cache.Put(entry);

            var requests = plan.DeleteRows.Distinct().OrderByDescending(r => r).Select(r => new Request
            {
                DeleteDimension = new DeleteDimensionRequest { Range = new DimensionRange { SheetId = sheetId, Dimension = "ROWS", StartIndex = r - 1, EndIndex = r } }
            }).ToList();

            // Add before deleting, so the sheet never runs out of unfrozen rows (Google refuses that).
            if (plan.Add.Count > 0)
            {
                var owner = new Dictionary<string, EpisodeHealthShow>(StringComparer.OrdinalIgnoreCase);
                foreach (var show in shows) foreach (var file in show.Files) owner[file.FullPath] = show;
                var add = plan.Add.Select(e =>
                {
                    var cells = Enumerable.Repeat((object)"", header.Count).ToList();
                    Action<string, string> set = (name, value) => cells[header.IndexOf(name)] = value;
                    set("Ignore", e.Ignored ? "X" : "");   // keeps the X when the file was only renamed
                    set("Show", owner[e.FullPath].Show.Title);
                    set("Episode", TvEpisodeHealth.EpisodeCode(e.FullPath));
                    set("Record Source", owner[e.FullPath].RecordSource);
                    set("First Error", e.FirstError ?? "");
                    set("File Date", e.LastWriteTimeUtc.ToLocalTime().ToString("yyyy-MM-dd"));
                    set("Checked", e.Checked);
                    set("Full Path", e.FullPath);
                    return (IList<object>)cells;
                }).ToList();
                for (int i = 0; i < add.Count; i += 500)
                {
                    var append = sheets.Spreadsheets.Values.Append(new ValueRange { Values = add.Skip(i).Take(500).ToList() }, spreadsheet, "'" + SheetName + "'!A1");
                    append.ValueInputOption = SpreadsheetsResource.ValuesResource.AppendRequest.ValueInputOptionEnum.RAW;
                    append.InsertDataOption = SpreadsheetsResource.ValuesResource.AppendRequest.InsertDataOptionEnum.INSERTROWS;
                    append.Execute();
                }
            }
            for (int i = 0; i < requests.Count; i += 500)
                sheets.Spreadsheets.BatchUpdate(new BatchUpdateSpreadsheetRequest { Requests = requests.Skip(i).Take(500).ToList() }, spreadsheet).Execute();
            return plan.Add.Count + " row(s) added to and " + requests.Count + " removed from '" + SheetName + "'";
        }

        private int EnsureSheet()
        {
            var existing = sheets.Spreadsheets.Get(spreadsheet).Execute().Sheets
                .FirstOrDefault(s => s.Properties.Title.Equals(SheetName, StringComparison.OrdinalIgnoreCase));
            if (existing != null)
            {
                var first = sheets.Spreadsheets.Values.Get(spreadsheet, "'" + SheetName + "'!A1:1").Execute().Values;
                if (first != null && first.Count > 0 && first[0].Count > 0) return existing.Properties.SheetId.Value;
            }
            int id = existing != null ? existing.Properties.SheetId.Value
                : sheets.Spreadsheets.BatchUpdate(new BatchUpdateSpreadsheetRequest
                {
                    Requests = new List<Request> { new Request { AddSheet = new AddSheetRequest { Properties = new SheetProperties
                    { Title = SheetName, GridProperties = new GridProperties { FrozenRowCount = 1 } } } } }
                }, spreadsheet).Execute().Replies[0].AddSheet.Properties.SheetId.Value;
            var update = sheets.Spreadsheets.Values.Update(new ValueRange { Values = new List<IList<object>> { Headers.Cast<object>().ToList() } }, spreadsheet, "'" + SheetName + "'!A1");
            update.ValueInputOption = SpreadsheetsResource.ValuesResource.UpdateRequest.ValueInputOptionEnum.RAW;
            update.Execute();
            return id;
        }
    }
}

namespace SheetsQuickstart
{
    partial class Program
    {
        // One full check reads about 27 MB/s. Three at once leaves room on the 1 Gb network for streaming.
        private const int EpisodeHealthWorkers = 3;

        private static void CheckTvEpisodeHealth()
        {
            Environment.ExitCode = 0;
            Type("What should be checked? Episodes already checked are skipped unless the file changed.", 0, 0, 1, "Cyan");
            Type("  Enter  = the whole TV library, newest files first", 0, 0, 1);
            Type("  30     = only files from the last 30 days (any number)", 0, 0, 1);
            Type("  Hulu   = only shows whose name or Record Source contains this text", 0, 0, 1);
            Type("  Z:\\TV\\Show\\Season 1 = only this show, season folder or episode file (drag it in); always checked again", 0, 0, 1);
            Type("  q      = cancel", 0, 0, 1);
            Console.Write("> ");
            string filter = (Console.ReadLine() ?? "q").Trim();
            if (filter.Equals("q", StringComparison.OrdinalIgnoreCase)) return;
            string target = TvEpisodeHealth.FilterPath(filter);
            if (target != null)
            {
                try
                {
                    target = new TvMediaFileSystem().CanonicalPath(target);   // a mapped drive becomes the \\server path the DB uses
                    if (!File.Exists(target) && !Directory.Exists(target)) { Type("Can't find " + target + ". Nothing was checked.", 0, 0, 1, "Yellow"); return; }
                }
                catch (Exception ex) when (ex is IOException || ex is ArgumentException || ex is NotSupportedException)
                {
                    Type("That path can't be used (" + ex.Message + "). Nothing was checked.", 0, 0, 1, "Yellow");
                    return;
                }
            }

            string cachePath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "BachFlixNfo", "TvEpisodeHealth.jsonl");
            var timer = Stopwatch.StartNew();
            var logLines = new List<string>();
            var badList = new List<string>();
            var errorList = new List<string>();
            int done = 0, ok = 0, warning = 0, total = 0;
            // Workers log too (paused / continuing).
            EpisodeHealthProgress progress = null;
            Action<string, string> log = (message, color) =>
            {
                lock (logLines)
                {
                    var line = progress;
                    if (line != null) line.Clear();
                    Type(message, 0, 0, 1, color);
                    logLines.Add(message);
                    if (line != null) line.Redraw();
                }
            };
            using (var cancellation = new CancellationTokenSource())
            {
                ConsoleCancelEventHandler cancel = (sender, e) => { e.Cancel = true; cancellation.Cancel(); };
                Console.CancelKeyPress += cancel;
                try
                {
                    log("57t - TV episode File Health. Ctrl+C stops safely; run 57t again to continue.", "Cyan");
                    VideoHealthCheck.RequireFfmpeg();
                    using (var service = CreateSheetsService())
                    using (var cache = new EpisodeHealthCache(cachePath, m => log(m, "Yellow")))
                    {
                        var sheet = new TvEpisodeHealthSheet(service, SPREADSHEET_ID);
                        IList<IList<object>> headers, rows;
                        sheet.Read(out headers, out rows);
                        if (TvEpisodeHealthSheet.DbColumn(headers) < 0)
                            log("The DB sheet has no '" + TvEpisodeHealthSheet.DbHeader + "' header in row 2. Add it to any empty column and the next update fills it in. " +
                                "BAD episodes are still listed in the '" + TvEpisodeHealthSheet.SheetName + "' sheet.", "Yellow");

                        int sourceColumn = headers[0].ToList().FindIndex(h => Convert.ToString(h).Trim() == "Record Source");
                        var files = new TvMediaFileSystem();
                        var resolver = new TvMediaDirectoryResolver(files);
                        var wanted = TvMediaSheet.ReadShows(headers, rows).Select(show =>
                        {
                            var row = rows[show.Row - 3];
                            return new EpisodeHealthShow { Show = show, RecordSource = sourceColumn >= 0 && sourceColumn < row.Count ? Convert.ToString(row[sourceColumn]).Trim() : "" };
                        }).Where(s => !string.IsNullOrWhiteSpace(s.Show.Locations) && (target != null
                            ? TvEpisodeHealth.ShowOverlaps(resolver.Resolve(s.Show), target)
                            : TvEpisodeHealth.ShowMatches(s.Show, s.RecordSource, filter))).ToList();

                        if (target != null && wanted.Count == 0)
                            log("No show in the DB has its folder at or around " + target + " (DB Locations column). Nothing to check.", "Yellow");
                        log("Looking for new or changed episodes in " + wanted.Count + " show(s)...", "Cyan");
                        var shows = new List<EpisodeHealthShow>();
                        int listed = 0;
                        foreach (var show in wanted)
                        {
                            cancellation.Token.ThrowIfCancellationRequested();
                            try
                            {
                                show.Files = TvEpisodeInventory.Collect(files, resolver.Resolve(show.Show), cancellation.Token);
                                shows.Add(show);
                            }
                            catch (OperationCanceledException) { throw; }
                            catch (Exception ex)
                            {
                                // Its saved results and sheet cells stay as they are.
                                string message = show.Show.Title + " (DB row " + show.Show.Row + "): could not list its folder: " + ex.Message;
                                errorList.Add(message);
                                log("  ERROR: " + message, "Red");
                            }
                            if (++listed % 100 == 0) log("  " + listed + "/" + wanted.Count + " shows listed", "Gray");
                        }
                        int renamed = TvEpisodeHealth.Reconcile(shows, cache, TvEpisodeHealthSheet.IsGone);
                        if (renamed > 0) log("Kept the results of " + renamed + " renamed/moved episode(s).", "Gray");

                        var queue = TvEpisodeHealth.Queue(shows, cache, TvEpisodeHealth.FilterDays(filter), DateTime.UtcNow, target);
                        total = queue.Count;
                        if (target != null && wanted.Count > 0 && total == 0)
                            log("Nothing under " + target + " counts as an episode file (extras, samples and trailers are skipped).", "Yellow");
                        long totalBytes = queue.Sum(j => j.File.SizeBytes), doneBytes = 0;
                        log("Episodes found: " + shows.Sum(s => s.Files.Count) + " | To check now: " + total + " (" + (totalBytes / 1e12).ToString("0.00") + " TB)", "Cyan");

                        var lastSync = Stopwatch.StartNew();
                        bool unsynced = true;
                        Action sync = () =>
                        {
                            lastSync.Restart();
                            try { log("  Google Sheet: " + sheet.Sync(shows, cache), "Cyan"); unsynced = false; }
                            catch (Exception ex) { unsynced = true; log("  Google Sheet update failed, will try again: " + ex.Message, "Yellow"); }
                        };
                        sync();   // clears fixed episodes and picks up Ignore marks before the long part
                        bool badPending = false;
                        var scanTimer = Stopwatch.StartNew();
                        progress = new EpisodeHealthProgress(logLines, () => "[" + done + "/" + total + " done]");
                        var scanner = new TvEpisodeHealthScanner(files, progress.Analyze, Directory.Exists,
                            m => log(m, "Yellow"), TimeSpan.FromSeconds(10), TimeSpan.FromMinutes(1));
                        try
                        {
                            scanner.Run(queue, EpisodeHealthWorkers, outcome =>
                            {
                                done++;
                                doneBytes += outcome.Job.File.SizeBytes;
                                string name = Path.GetFileName(outcome.Job.File.FullPath);
                                string left = "";
                                if (doneBytes > 0 && done < total)
                                {
                                    var remaining = TimeSpan.FromSeconds(scanTimer.Elapsed.TotalSeconds * Math.Max(0, totalBytes - doneBytes) / doneBytes);
                                    left = " | left ~" + (remaining.TotalDays >= 1 ? (int)remaining.TotalDays + "d " : "") + remaining.Hours + "h " + remaining.Minutes + "m";
                                }
                                string prefix = "[" + done + "/" + total + "] ";
                                string suffix = " (" + (int)outcome.Elapsed.TotalSeconds + "s" + left + ")";
                                if (outcome.Entry == null)
                                {
                                    errorList.Add(outcome.Job.File.FullPath + ": " + outcome.Error);
                                    log(prefix + "NOT CHECKED " + name + ": " + outcome.Error + suffix, "Yellow");
                                }
                                else
                                {
                                    cache.Put(outcome.Entry);
                                    unsynced = true;
                                    if (outcome.Entry.Status == "BAD")
                                    {
                                        badPending = true;
                                        badList.Add(outcome.Entry.FullPath + " | " + outcome.Entry.FirstError);
                                        log(prefix + "BAD " + name + ": " + outcome.Entry.FirstError + suffix, "Red");
                                    }
                                    else if (outcome.Entry.Status == "WARNING") { warning++; log(prefix + "WARNING " + name + ": " + outcome.Entry.FirstError + suffix, "Yellow"); }
                                    else { ok++; log(prefix + "OK " + name + suffix, "Green"); }
                                }
                                // A bad episode reaches the sheet within about a minute, everything else every 10.
                                if (lastSync.Elapsed.TotalMinutes >= (badPending ? 1 : 10)) { sync(); badPending = unsynced && badPending; }
                            }, cancellation.Token);
                        }
                        finally
                        {
                            var line = progress;
                            progress = null;
                            line.Dispose();
                            if (unsynced) sync();
                        }
                    }
                }
                catch (OperationCanceledException) { log("Stopped. Finished episodes are saved; run 57t again to continue.", "Yellow"); Environment.ExitCode = 1; }
                catch (Exception ex) { log("57t stopped (" + ex.GetType().Name + "): " + ex.Message + ". Finished episodes are saved.", "Red"); Environment.ExitCode = 1; }
                finally { Console.CancelKeyPress -= cancel; }
            }
            log("Checked " + (ok + warning + badList.Count) + " of " + total + " in " + timer.Elapsed.ToString(@"d\.hh\:mm\:ss") + ": " + ok + " OK, " + warning + " WARNING, " + badList.Count + " BAD, " + errorList.Count + " not checked", "Cyan");
            if (badList.Count > 0) { log("BAD episodes (re-record these):", "Red"); foreach (string line in badList) log("  " + line, "Red"); }
            if (errorList.Count > 0) { log("Could not be checked (tried again next time):", "Yellow"); foreach (string line in errorList) log("  " + line, "Yellow"); }
            string error;
            string logPath = BachFlixLog.WriteBachFlixLog(logLines, "TV Episode Health", "TvEpisodeHealth", out error);
            if (logPath != null) Type("Scan log: " + logPath, 0, 0, 1, "Cyan");
            else if (error != null) DisplayMessage("error", "Could not save scan log: " + error);
        }
    }
}
