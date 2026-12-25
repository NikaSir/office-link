// Derived from Office Mail Ticker, MIT, commit c5a749363a7d424a6ce104e57e73472d58d380cb.
using System;
using System.IO;
using System.Security;

namespace OfficeTools.Unified.Tree
{
    internal static class SettingsFile
    {
        internal const string OptionsFileName = "options.txt";

        internal static string GetPath(string fileName)
        {
            string directory = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            return string.IsNullOrEmpty(directory) ? null : Path.Combine(directory, "OutlookMailTicker", fileName);
        }

        internal static bool IsAccessError(Exception error)
        {
            return error is IOException || error is UnauthorizedAccessException || error is SecurityException;
        }
    }
}
