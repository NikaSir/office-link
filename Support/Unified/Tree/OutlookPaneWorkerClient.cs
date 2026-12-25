// Derived from Office Mail Ticker, MIT, commit c5a749363a7d424a6ce104e57e73472d58d380cb.
using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Threading;
using System.Threading.Tasks;

namespace OfficeTools.Unified.Tree
{
    internal sealed class PaneReadResult
    {
        internal readonly PaneConversation Conversation;
        internal readonly bool CanRetry;

        internal PaneReadResult(PaneConversation conversation, bool canRetry = false)
        {
            Conversation = conversation;
            CanRetry = canRetry;
        }
    }

    internal sealed class PaneWorkerClient : IDisposable
    {
        private const int RequestTimeout = 15000;
        private readonly string executable;
        private readonly SemaphoreSlim pending = new SemaphoreSlim(1);
        private readonly object gate = new object();
        private RunningWorker worker;
        private volatile bool disposed;

        internal PaneWorkerClient(string executable)
        {
            this.executable = executable;
        }

        internal async Task<PaneReadResult> ReadAsync(string entryId, string storeId, bool attachments = false)
        {
            if (!OutlookPaneProtocol.IsValidId(entryId) || !OutlookPaneProtocol.IsValidId(storeId))
                throw new ArgumentException("The selected Outlook item must have valid identifiers.");
            await pending.WaitAsync().ConfigureAwait(false);
            try
            {
                using (var cancellation = new CancellationTokenSource())
                {
                    CancellationToken token = cancellation.Token;
                    Task<PaneConversation> read = Task.Run(() => Exchange(entryId, storeId, token,attachments), token);
                    if (await Task.WhenAny(read, Task.Delay(RequestTimeout, token)).ConfigureAwait(false) == read)
                    {
                        cancellation.Cancel();
                        return new PaneReadResult(await read.ConfigureAwait(false));
                    }

                    cancellation.Cancel();
                    StopWorker();
                    IgnoreFailure(read);
                    return new PaneReadResult(PaneConversation.Message("Outlook не успел загрузить переписку."), true);
                }
            }
            catch (OutlookPackageTrustException error)
            {
                StopWorker();
                return new PaneReadResult(PaneConversation.Message(error.Message));
            }
            catch (Exception error)
            {
                if (!(error is IOException) && !(error is InvalidDataException) && !(error is Win32Exception) &&
                    !(error is InvalidOperationException) && !(error is UnauthorizedAccessException) &&
                    !(error is ArgumentException))
                    throw;
                int? code=WorkerExitCode();
                StopWorker();
                return new PaneReadResult(PaneConversation.Message(DescribeFailure(error,code)),
                    error is IOException && code!=42 && code!=43);
            }
            finally
            {
                pending.Release();
            }
        }

        internal static async Task<ExportResult> ExportAsync(string executable,ExportRequest request,CancellationToken cancel)
        {
            ExportWire.Validate(request);
            using(var timeout=CancellationTokenSource.CreateLinkedTokenSource(cancel)){
                timeout.CancelAfter(TimeSpan.FromMinutes(5));
                var token=timeout.Token;
                try{
                    return await Task.Run(()=>{
                        token.ThrowIfCancellationRequested();
                        using(var package=OutlookPackageTrust.OpenVerifiedTicker(executable)){
                            string arguments;
                            using(var outlook=Process.GetCurrentProcess())arguments=ExportRequest.Switch+" "+outlook.Id.ToString(CultureInfo.InvariantCulture);
                            var start=new ProcessStartInfo(package.ExePath,arguments){
                                WorkingDirectory=Path.GetDirectoryName(package.ExePath),UseShellExecute=false,CreateNoWindow=true,
                                RedirectStandardInput=true,RedirectStandardOutput=true
                            };
                            using(var child=Process.Start(start)){
                                if(child==null)throw new IOException("Export worker not started.");
                                using(token.Register(()=>{try{if(!child.HasExited)child.Kill();}catch(InvalidOperationException){}catch(Win32Exception){}})){
                                    token.ThrowIfCancellationRequested();
                                    ExportWire.WriteRequest(child.StandardInput.BaseStream,request);
                                    var result=ExportWire.ReadResult(child.StandardOutput.BaseStream);
                                    if(!child.WaitForExit(3000)||child.ExitCode!=0)throw new IOException("Export worker failed.");
                                    if(result.Saved<0||result.Duplicates<0||result.Failed<0||
                                        (long)result.Saved+result.Duplicates+result.Failed!=request.Records.Length)
                                        throw new InvalidDataException("Invalid export result.");
                                    return result;
                                }
                            }
                        }
                    },token).ConfigureAwait(false);
                }catch(Exception error){
                    if(error is IOException||error is InvalidDataException||error is InvalidOperationException||error is ArgumentException||
                        error is UnauthorizedAccessException||error is Win32Exception||error is OperationCanceledException||error is OutlookPackageTrustException)return null;
                    throw;
                }
            }
        }

        private static void IgnoreFailure(Task task)
        {
            task.ContinueWith(fault => GC.KeepAlive(fault.Exception), TaskContinuationOptions.OnlyOnFaulted);
        }

        private PaneConversation Exchange(string entryId, string storeId, CancellationToken token,bool attachments)
        {
            Process active = GetOrStartWorker(token);
            if (active == null)
                return PaneConversation.Message("Панель переписки закрыта.");
            token.ThrowIfCancellationRequested();
            byte version=attachments ? OutlookPaneProtocol.ReceiptAttachmentVersion : OutlookPaneProtocol.ReceiptVersion;
            OutlookPaneProtocol.WriteRequest(active.StandardInput.BaseStream, entryId, storeId,version);
            PaneConversation result = OutlookPaneProtocol.ReadConversation(active.StandardOutput.BaseStream,version);
            if (result == null)
                throw new EndOfStreamException();
            return result;
        }

        private Process GetOrStartWorker(CancellationToken token)
        {
            lock (gate)
            {
                if (disposed)
                    return null;
                token.ThrowIfCancellationRequested();
                if (worker != null)
                    return worker.Process;
            }

            // File verification and process startup must leave the stop lock available to the timeout.
            RunningWorker started = StartWorker(token);
            lock (gate)
            {
                if (!disposed && !token.IsCancellationRequested)
                {
                    worker = started;
                    return started.Process;
                }
            }
            started.Dispose();
            token.ThrowIfCancellationRequested();
            return null;
        }

        private RunningWorker StartWorker(CancellationToken token)
        {
            var package = OutlookPackageTrust.OpenVerifiedTicker(executable);
            try
            {
                string arguments;
                using (Process outlook = Process.GetCurrentProcess())
                    arguments = OutlookPaneProtocol.WorkerSwitch + " " + outlook.Id.ToString(CultureInfo.InvariantCulture);
                var start = new ProcessStartInfo(package.ExePath, arguments)
                {
                    WorkingDirectory = Path.GetDirectoryName(package.ExePath),
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardInput = true,
                    RedirectStandardOutput = true
                };
                token.ThrowIfCancellationRequested();
                Process child = Process.Start(start);
                if (child == null)
                    throw new InvalidOperationException("The Outlook pane worker could not start.");
                return new RunningWorker(child, package);
            }
            catch
            {
                package.Dispose();
                throw;
            }
        }

        private int? WorkerExitCode()
        {
            lock(gate)
            {
                if(worker==null)return null;
                try
                {
                    if(worker.Process.HasExited||worker.Process.WaitForExit(250))return worker.Process.ExitCode;
                }
                catch(InvalidOperationException){} catch(Win32Exception){}
                return null;
            }
        }

        internal static string DescribeFailure(Exception error,int? exitCode)
        {
            if(exitCode==42)return "Mail Ticker отказал в запуске дерева (код 42). Проверьте настройки и версию Office Tools.";
            if(exitCode==43)return "Mail Ticker отклонил параметры запроса (код 43). Проверьте согласованность комплекта Office Tools.";
            if(exitCode.HasValue)return "Обработчик Mail Ticker завершился до ответа (код "+exitCode.Value.ToString(CultureInfo.InvariantCulture)+").";
            if(error is InvalidDataException)return "Mail Ticker вернул несовместимый ответ. Проверьте версию комплекта.";
            if(error is IOException)return "Прерван обмен с Mail Ticker (0x"+unchecked((uint)error.HResult).ToString("X8",CultureInfo.InvariantCulture)+").";
            return "Не удалось запустить обработчик Mail Ticker (0x"+unchecked((uint)error.HResult).ToString("X8",CultureInfo.InvariantCulture)+").";
        }

        internal static void Check()
        {
            var error=new EndOfStreamException("private content");
            if(!DescribeFailure(error,42).Contains("42")||!DescribeFailure(error,43).Contains("43")||
                DescribeFailure(error,null).Contains("private content"))throw new Exception("Safe worker diagnostics");
        }

        private void StopWorker()
        {
            RunningWorker active;
            lock (gate)
            {
                active = worker;
                worker = null;
            }

            if (active != null)
                active.Dispose();
        }

        private sealed class RunningWorker : IDisposable
        {
            internal readonly Process Process;
            private readonly OutlookPackageTrust.VerifiedTicker package;

            internal RunningWorker(Process process, OutlookPackageTrust.VerifiedTicker package)
            {
                Process = process;
                this.package = package;
            }

            public void Dispose()
            {
                using (package)
                using (Process)
                {
                    try
                    {
                        if (!Process.HasExited)
                            Process.Kill();
                    }
                    catch (InvalidOperationException) { }
                    catch (Win32Exception) { }
                }
            }
        }

        public void Dispose()
        {
            // Reject queued work immediately without waiting for process startup on Outlook's UI thread.
            disposed = true;
            Task.Run((Action)StopWorker);
        }
    }
}
