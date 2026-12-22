using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace VerticalSheetTabs
{
    // A small log of what went wrong (%LocalAppData%\VerticalSheetTabs\addin_log.txt), so that a trouble seen in use can be looked into
    // afterwards. The names of workbooks and sheets, and the text of exceptions (which may hold a path), are never written.
    // Nothing here may disturb the caller: every failure to write is ignored.
    public static class AddInLog
    {
        private const long MaxBytes = 512 * 1024; // (then the file becomes addin_log.old.txt, and a new one begins)
        private static readonly TimeSpan Quiet = TimeSpan.FromMinutes(1);

        private class Seen
        {
            public DateTime At;
            public int Skipped;
        }

        private static readonly object Gate = new object();
        private static readonly Dictionary<string, Seen> Last = new Dictionary<string, Seen>();

        // The folder of the log (the tests set their own).
        public static string Folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "VerticalSheetTabs");

        public static string FilePath { get { return Path.Combine(Folder, "addin_log.txt"); } }

        public static void Info(string text)
        {
            Write(text);
        }

        // The same trouble at the same place is written once a minute at most, with the number of times it was left out:
        // the sync runs several times a second.
        public static void Error(string where, Exception ex)
        {
            Note(where, ex == null ? "" : ex.GetType().Name + " 0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture), DateTime.UtcNow);
        }

        public static void Warn(string where, string what)
        {
            Note(where, what, DateTime.UtcNow);
        }

        internal static void Note(string where, string what, DateTime now)
        {
            try
            {
                int skipped = 0;
                lock (Gate)
                {
                    string key = where + "|" + what;
                    Seen seen;
                    if (Last.TryGetValue(key, out seen))
                    {
                        if (now - seen.At < Quiet) { seen.Skipped++; return; }
                        skipped = seen.Skipped;
                    }
                    Last[key] = new Seen { At = now };
                }
                Write("! " + where + ": " + what + (skipped > 0 ? " (+" + skipped + ")" : ""));
            }
            catch (Exception)
            {
            }
        }

        private static void Write(string text)
        {
            try
            {
                lock (Gate)
                {
                    Directory.CreateDirectory(Folder);
                    var file = new FileInfo(FilePath);
                    if (file.Exists && file.Length > MaxBytes)
                    {
                        string old = Path.Combine(Folder, "addin_log.old.txt");
                        File.Delete(old);
                        File.Move(FilePath, old);
                    }
                    string line = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff", CultureInfo.InvariantCulture)
                        + " [" + System.Diagnostics.Process.GetCurrentProcess().Id + "] " + text + "\r\n";
                    // (another Excel may write at the same time)
                    using (var stream = new FileStream(FilePath, FileMode.Append, FileAccess.Write, FileShare.ReadWrite | FileShare.Delete))
                    {
                        byte[] bytes = Encoding.UTF8.GetBytes(line);
                        stream.Write(bytes, 0, bytes.Length);
                    }
                }
            }
            catch (Exception)
            {
                // No log then.
            }
        }
    }
}
