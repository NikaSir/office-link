using System.IO;

namespace OfficeTools.Unified
{
    // One immutable identity shared by setup, both COM consumers and the settings EXE.
    // The full payload digests remain compiled into consumers, never taken from this path.
    internal static class SettingsLayout
    {
        internal const string Version = "1.1.1-beta011";
        internal const string FileVersion = "1.1.1.11";
        internal const string Executable = "OfficeToolsAddinSettings.exe";
        internal const string Configuration = Executable + ".config";
        internal const string Manifest = "SHA256SUMS.txt";

        internal static string DirectoryFor(string documents)
        {
            if (string.IsNullOrEmpty(documents)) throw new IOException("Системная папка «Документы» недоступна.");
            return Path.Combine(documents, "Office Tools", "Extensions", "Office Tools Add-in", "Settings", Version);
        }

        internal static string ManifestText(string executableHash, string configurationHash)
        {
            return executableHash + "  " + Executable + "\n" + configurationHash + "  " + Configuration + "\n";
        }
    }
}
