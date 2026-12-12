using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using Newtonsoft.Json;

namespace BachFlixNfo.Features
{
    // Remembers which TVDB show a recorded folder belongs to when its name can't be found in the DB sheet
    // (e.g. StreamFab's "Euphoria" is "Euphoria (US) (2019)"). Asked once per folder name in 55m.
    internal sealed class TvShowPicks
    {
        internal sealed class Pick
        {
            public string TvdbId = "";   // blank = never ask about this folder
            public string Name = "";
            public bool IsMovie;          // the folder is a movie (or TV special) that StreamFab saved as a show
        }

        private readonly string path;
        private readonly Dictionary<string, Pick> picks = new Dictionary<string, Pick>(StringComparer.OrdinalIgnoreCase);

        public TvShowPicks(string path)
        {
            this.path = path;
            if (!File.Exists(path)) return;
            // An unreadable file throws: better to stop than to overwrite the saved picks.
            var saved = JsonConvert.DeserializeObject<Dictionary<string, Pick>>(File.ReadAllText(path));
            foreach (var kv in saved ?? new Dictionary<string, Pick>()) if (kv.Value != null) picks[kv.Key] = kv.Value;
        }

        public bool Contains(string folderName) { return picks.ContainsKey(folderName); }

        public bool IsMovie(string folderName)
        {
            Pick pick;
            return picks.TryGetValue(folderName, out pick) && pick.IsMovie;
        }

        public void SaveMovie(string folderName)
        {
            picks[folderName] = new Pick { IsMovie = true };
            Write();
        }

        // The remembered show, or null when there is none (or it was marked "never ask").
        public KnownTvShow Find(string folderName)
        {
            Pick pick;
            if (!picks.TryGetValue(folderName, out pick) || string.IsNullOrWhiteSpace(pick.TvdbId)) return null;
            return new KnownTvShow { TvdbId = pick.TvdbId, Name = pick.Name };
        }

        public void Save(string folderName, KnownTvShow show)
        {
            picks[folderName] = show == null ? new Pick() : new Pick { TvdbId = show.TvdbId, Name = show.Name };
            Write();
        }

        private void Write()
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            string temp = path + ".tmp";
            File.WriteAllText(temp, JsonConvert.SerializeObject(picks, Formatting.Indented));
            if (File.Exists(path)) File.Replace(temp, path, null); else File.Move(temp, path);
        }

        private static readonly Regex TrailingParens = new Regex(@"(\s*\([^()]*\))+\s*$", RegexOptions.Compiled);

        // "Euphoria (US) (2019)" -> "euphoria"
        private static string BareTitle(string name)
        {
            return TvEpisodeMatcher.NormalizeTitle(TrailingParens.Replace((name ?? "").Replace('_', ' '), ""));
        }

        // DB shows the folder could be: same title without (US)/(2019) first, then titles where one starts with the other.
        public static List<KnownTvShow> Suggestions(string title, IEnumerable<KnownTvShow> dbShows, int max = 5)
        {
            string key = BareTitle(title);
            if (key.Length == 0) return new List<KnownTvShow>();
            return dbShows.GroupBy(s => s.TvdbId).Select(g => g.First())
                .Select(s => new { Show = s, Title = BareTitle(s.Name) })
                .Where(x => x.Title.Length > 0 && (x.Title == key
                    || x.Title.StartsWith(key + " ", StringComparison.Ordinal)
                    || key.StartsWith(x.Title + " ", StringComparison.Ordinal)))
                .OrderBy(x => x.Title == key ? 0 : 1)
                .ThenByDescending(x => Math.Min(x.Title.Length, key.Length))
                .ThenBy(x => x.Show.Name, StringComparer.OrdinalIgnoreCase)
                .Take(max).Select(x => x.Show).ToList();
        }

        // Asks which show a folder is and remembers the answer. Returns null when skipped (Enter, or no input available;
        // nothing is remembered, and 55m leaves a skipped folder on its source drive), "x" or "m".
        public KnownTvShow Ask(string folderName, IEnumerable<string> files, IList<KnownTvShow> dbShows,
            Func<string, IList<KnownTvShow>> searchTvdb,   // title -> TVDB shows
            Func<string, KnownTvShow> loadTvdb,            // TVDB ID or slug -> show
            Action<string, string> log, Func<string> readLine)
        {
            string query = folderName.Replace('_', ' ').Trim();
            while (true)
            {
                var options = Suggestions(query, dbShows);
                int fromDb = options.Count;
                try
                {
                    foreach (var s in searchTvdb(query))
                        if (options.All(o => o.TvdbId != s.TvdbId)) options.Add(s);
                }
                catch (Exception ex) { log("warning", "  TVDB search failed: " + ex.Message); }

                log("warning", "Which show is '" + folderName + "'? It isn't in the DB sheet under that name.");
                foreach (string f in files.Take(2)) log("data", "    e.g. " + Path.GetFileName(f));
                for (int i = 0; i < options.Count; i++)
                    log("data", "  " + (i + 1) + ". " + options[i].Name + "  [" + (i < fromDb ? "DB sheet, " : "") + "TVDB " + options[i].TvdbId + "]");
                if (options.Count == 0) log("data", "  (nothing found for '" + query + "')");
                log("info", "Number, TVDB ID, TVDB link, or another title to search. Enter = skip (don't move it this run), x = move it and never ask again, m = it's a movie:");

                string answer = (readLine() ?? "").Trim();
                if (answer.Length == 0) return null;
                if (answer.Equals("x", StringComparison.OrdinalIgnoreCase)) { Save(folderName, null); return null; }
                if (answer.Equals("m", StringComparison.OrdinalIgnoreCase))
                {
                    SaveMovie(folderName);
                    log("success", "  Remembered: " + folderName + " is a movie. 55m will move it with the movies.");
                    return null;
                }

                KnownTvShow picked = null;
                int number;
                bool isNumber = int.TryParse(answer, out number);
                var link = Regex.Match(answer, @"thetvdb\.com/series/(?<slug>[^/?#\s]+)", RegexOptions.IgnoreCase);
                if (isNumber && number >= 1 && number <= options.Count) picked = options[number - 1];
                else if (link.Success || (isNumber && number > 1000))
                {
                    try { picked = loadTvdb(link.Success ? link.Groups["slug"].Value : answer); }
                    catch (Exception ex) { log("error", "  " + ex.Message); }
                    if (picked == null) continue;
                }
                else { query = answer; continue; }

                var inDb = dbShows.FirstOrDefault(s => s.TvdbId == picked.TvdbId);
                if (inDb != null) picked = inDb;
                else
                {
                    log("warning", "  Not in the DB sheet. Episodes will be named '" + picked.Name + "'. Enter = OK, b = back, or type another 'Show (Year)':");
                    string name = (readLine() ?? "").Trim();
                    if (name.Equals("b", StringComparison.OrdinalIgnoreCase)) continue;
                    if (name.Length > 0) picked = new KnownTvShow { TvdbId = picked.TvdbId, Name = name };
                }
                Save(folderName, picked);
                log("success", "  Remembered: " + folderName + " = " + picked.Name + " [TVDB " + picked.TvdbId + "]");
                return picked;
            }
        }
    }
}
