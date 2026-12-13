using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace BachFlixNfo.Features
{
    // Angel Studios downloads are named after the web page title:
    //   movie:   "Watch Indivisible on Angel"
    //   episode: "Watch Homestead: The Series S2E3: Charlie Mike on Angel"
    // (the colons may come through as "_", "-", "：" or be dropped, since Windows file names can't hold ":").
    // 55m cleans these up before anything else: movies become "Indivisible.mp4", episodes go into a
    // StreamFab-style "Show\S02\Show S02E03 Title.mp4" folder so the TV episode check picks them up.
    internal static class AngelFileNames
    {
        // "Watch " ... " on Angel", with an optional " (1)" a browser adds for a second download.
        private static readonly Regex Wrapper = new Regex(
            @"^\s*Watch\s+(?<name>.+?)\s+on\s+Angel(?:\s*\(\d+\))?\s*$",
            RegexOptions.Compiled | RegexOptions.IgnoreCase);

        // "<show> S2E3<sep><title>", the title is optional.
        private static readonly Regex Episode = new Regex(
            @"^(?<show>.+?)[\s:_\-：]+S(?<s>\d{1,2})\s*E(?<e>\d{1,3})(?![0-9])(?:[\s:_\-：]+(?<title>.*))?$",
            RegexOptions.Compiled | RegexOptions.IgnoreCase);

        // Record Source value (and Output folder name) for Angel downloads, spelled as in the sheet.
        internal const string RecordSource = "Angel Studios";

        private static readonly string[] VideoExtensions = { ".mp4", ".mkv", ".m4v", ".avi", ".webm" };

        internal sealed class AngelName
        {
            public string Title;      // movie title, or the show name for an episode
            public int? Season;
            public int? Episode;
            public string EpisodeTitle;
            public bool IsEpisode { get { return Season.HasValue; } }
        }

        // True when the name (without extension) is an Angel Studios "Watch ... on Angel" name.
        public static bool TryParse(string fileNameWithoutExtension, out AngelName result)
        {
            result = null;
            var wrapped = Wrapper.Match(fileNameWithoutExtension ?? "");
            if (!wrapped.Success) return false;

            string name = wrapped.Groups["name"].Value;
            var episode = Episode.Match(name);
            if (episode.Success)
            {
                result = new AngelName
                {
                    Title = CleanPart(episode.Groups["show"].Value),
                    Season = int.Parse(episode.Groups["s"].Value, CultureInfo.InvariantCulture),
                    Episode = int.Parse(episode.Groups["e"].Value, CultureInfo.InvariantCulture),
                    EpisodeTitle = CleanPart(episode.Groups["title"].Value)
                };
            }
            else
            {
                result = new AngelName { Title = CleanPart(name) };
            }
            return result.Title.Length > 0;
        }

        // For matching only: "Watch Indivisible on Angel" -> "Indivisible". Anything else comes back unchanged.
        public static string StripWrapper(string name)
        {
            AngelName parsed;
            if (!TryParse(name, out parsed)) return name;
            return parsed.IsEpisode ? EpisodeFileName(parsed) : parsed.Title;
        }

        // "Homestead: The Series" -> "Homestead - The Series" (safe for a file or folder name).
        private static string CleanPart(string part)
        {
            string t = (part ?? "").Replace('：', ':');
            t = Regex.Replace(t, @"\s*:\s*", " - ");
            t = Regex.Replace(t, @"\s+_\s+|_", " ");
            foreach (char c in Path.GetInvalidFileNameChars()) t = t.Replace(c.ToString(), "");
            t = Regex.Replace(t, @"\s+", " ");
            return t.Trim(' ', '-', '.');
        }

        private static string EpisodeFileName(AngelName n)
        {
            string number = "S" + n.Season.Value.ToString("00") + "E" + n.Episode.Value.ToString("00");
            return string.IsNullOrEmpty(n.EpisodeTitle) ? n.Title + " " + number : n.Title + " " + number + " " + n.EpisodeTitle;
        }

        // Renames every Angel video found loose in a provider folder or one level down in a movie folder,
        // with its subtitles and other files that share its name. Returns how many videos were renamed.
        public static int CleanUpOutputFolders(IEnumerable<string> outputRoots, Action<string, string> log)
        {
            int renamed = 0;
            foreach (string root in outputRoots)
            {
                if (!Directory.Exists(root)) continue;
                IEnumerable<string> providers;
                try { providers = OutputMediaFolders.GetProviderFolders(root).ToList(); }
                catch (Exception ex) { log("warning", "Could not read " + root + ": " + ex.Message); continue; }

                foreach (string provider in providers)
                {
                    var folders = new List<string> { provider };
                    try { folders.AddRange(Directory.GetDirectories(provider).Where(d => Directory.GetDirectories(d).Length == 0)); }
                    catch (Exception ex) { log("warning", "Could not read " + provider + ": " + ex.Message); }

                    foreach (string folder in folders)
                    {
                        string[] files;
                        try { files = Directory.GetFiles(folder); }
                        catch { continue; }
                        foreach (string video in files.Where(IsVideo))
                            if (CleanUpOne(video, provider, folder, files, log)) renamed++;
                    }
                }
            }
            return renamed;
        }

        private static bool IsVideo(string path)
        {
            string ext = Path.GetExtension(path);
            return VideoExtensions.Any(v => string.Equals(v, ext, StringComparison.OrdinalIgnoreCase));
        }

        private static bool CleanUpOne(string video, string provider, string folder, string[] folderFiles, Action<string, string> log)
        {
            string baseName = Path.GetFileNameWithoutExtension(video);
            AngelName parsed;
            if (!TryParse(baseName, out parsed)) return false;

            // The recorder saves Angel downloads in its YouTube folder, and the folder name becomes the
            // Record Source, so move them into an "Angel Studios" folder next to it.
            string angelProvider = Path.Combine(Path.GetDirectoryName(provider.TrimEnd('\\', '/')), RecordSource);

            string targetFolder;
            string newBase;
            if (parsed.IsEpisode)
            {
                // Episodes go into Show\S02\ under the provider folder, like StreamFab saves shows.
                targetFolder = Path.Combine(angelProvider, parsed.Title, "S" + parsed.Season.Value.ToString("00"));
                newBase = EpisodeFileName(parsed);
            }
            else
            {
                // A loose movie stays loose; a movie in its own folder keeps a folder (with the Angel name cleaned up).
                targetFolder = string.Equals(folder.TrimEnd('\\', '/'), provider.TrimEnd('\\', '/'), StringComparison.OrdinalIgnoreCase)
                    ? angelProvider
                    : Path.Combine(angelProvider, StripWrapper(Path.GetFileName(folder.TrimEnd('\\', '/'))));
                newBase = parsed.Title;
            }

            // The video plus anything named after it: "name.srt", "name.en.srt", "name.jpg"...
            var moves = folderFiles
                .Where(f => Path.GetFileName(f).StartsWith(baseName + ".", StringComparison.OrdinalIgnoreCase))
                .Select(f => new { From = f, To = Path.Combine(targetFolder, newBase + Path.GetFileName(f).Substring(baseName.Length)) })
                .ToList();

            var taken = moves.FirstOrDefault(m => File.Exists(m.To));
            if (taken != null)
            {
                log("warning", "[ANGEL] Not renamed, a file is already there: " + taken.To);
                return false;
            }

            try
            {
                Directory.CreateDirectory(targetFolder);
                foreach (var m in moves) File.Move(m.From, m.To);
            }
            catch (Exception ex)
            {
                log("warning", "[ANGEL] Could not rename '" + Path.GetFileName(video) + "': " + ex.Message);
                return false;
            }

            string shown = Path.Combine(targetFolder, newBase + Path.GetExtension(video)).Substring(Path.GetDirectoryName(angelProvider).Length + 1);
            log("success", "[ANGEL] " + Path.GetFileName(video) + "  ->  " + shown);
            return true;
        }
    }
}
