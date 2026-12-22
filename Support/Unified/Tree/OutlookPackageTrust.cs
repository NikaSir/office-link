using System;
using System.IO;
using System.Collections.Generic;
namespace OfficeTools.Unified.Tree
{
    internal sealed class OutlookPackageTrustException : InvalidOperationException
    {
        internal OutlookPackageTrustException(Exception cause) : base("Версия или целостность Mail Ticker не подтверждена. Используйте согласованный комплект Office Tools.", cause) { }
    }
    internal static class OutlookPackageTrust
    {
        internal sealed class VerifiedTicker : IDisposable
        {
            internal readonly string ExePath;
            private readonly List<FileStream> streams;
            internal VerifiedTicker(string path, List<FileStream> streams) { ExePath = path; this.streams = streams; }
            public void Dispose() { foreach(var stream in streams) stream.Dispose(); }
        }
        internal static VerifiedTicker OpenVerifiedTicker(string path)
        {
            var streams = new List<FileStream>();
            try
            {
                if (!String.Equals(path, ModuleCommands.TickerPath(), StringComparison.OrdinalIgnoreCase) || !ModuleCommands.TreeEnabled())
                    throw new InvalidOperationException("Tree not enabled");
                var directory = Path.GetDirectoryName(path);
                foreach(var file in ModuleCommands.TickerFiles())
                    streams.Add(ModuleCommands.OpenVerified(Path.Combine(directory,file[0]),file[1]));
                return new VerifiedTicker(path, streams);
            }
            catch(Exception error)
            {
                foreach(var stream in streams) stream.Dispose();
                throw new OutlookPackageTrustException(error);
            }
        }
    }
}
