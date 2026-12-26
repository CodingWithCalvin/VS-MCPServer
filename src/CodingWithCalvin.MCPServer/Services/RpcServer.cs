using System;
using System.Collections.Generic;
using System.ComponentModel.Composition;
using System.IO.Pipes;
using System.Threading;
using System.Threading.Tasks;
using CodingWithCalvin.MCPServer.Shared;
using CodingWithCalvin.MCPServer.Shared.Models;
using StreamJsonRpc;

namespace CodingWithCalvin.MCPServer.Services;

[Export(typeof(IRpcServer))]
[PartCreationPolicy(CreationPolicy.Shared)]
public class RpcServer : IRpcServer, IVisualStudioRpc
{
    /// <summary>How long <see cref="StopAsync"/> waits for the pipe listener loop to unwind.</summary>
    private const int ListenerStopTimeoutMs = 2000;

    /// <summary>Upper bound on the blocking wait performed by <see cref="Dispose"/>.</summary>
    private const int DisposeTimeoutMs = 3000;

    private readonly IVisualStudioService _vsService;
    private NamedPipeServerStream? _pipeServer;
    private JsonRpc? _jsonRpc;
    private IServerRpc? _serverProxy;
    private CancellationTokenSource? _cts;
    private Task? _listenerTask;
    private bool _disposed;

    public string PipeName { get; private set; } = string.Empty;
    public bool IsListening { get; private set; }
    public bool IsConnected => _serverProxy != null;

    [ImportingConstructor]
    public RpcServer(IVisualStudioService vsService)
    {
        _vsService = vsService;
    }

    public async Task StartAsync(string pipeName)
    {
        if (IsListening)
        {
            return;
        }

        PipeName = pipeName;
        _cts = new CancellationTokenSource();
        IsListening = true;

        _listenerTask = Task.Run(() => ListenAsync(_cts.Token));
        await Task.CompletedTask;
    }

    private async Task ListenAsync(CancellationToken cancellationToken)
    {
        while (!cancellationToken.IsCancellationRequested)
        {
            try
            {
                _pipeServer = new NamedPipeServerStream(
                    PipeName,
                    PipeDirection.InOut,
                    1,
                    PipeTransmissionMode.Byte,
                    PipeOptions.Asynchronous);

                await _pipeServer.WaitForConnectionAsync(cancellationToken).ConfigureAwait(false);

                _jsonRpc = JsonRpc.Attach(_pipeServer, this);
                _serverProxy = _jsonRpc.Attach<IServerRpc>();
                await _jsonRpc.Completion.ConfigureAwait(false);
            }
            catch (OperationCanceledException)
            {
                break;
            }
            catch (Exception)
            {
                // Connection lost, restart listening — unless we are shutting down, in which
                // case backing off would throw straight out of this catch block and fault the
                // listener task.
                if (cancellationToken.IsCancellationRequested)
                {
                    break;
                }

                try
                {
                    await Task.Delay(100, cancellationToken).ConfigureAwait(false);
                }
                catch (Exception)
                {
                    break;
                }
            }
            finally
            {
                _serverProxy = null;
                _jsonRpc?.Dispose();
                _jsonRpc = null;
                _pipeServer?.Dispose();
                _pipeServer = null;
            }
        }
    }

    /// <remarks>
    /// Called from package disposal, so every await must use <c>ConfigureAwait(false)</c> —
    /// see the note on <see cref="ServerProcessManager.StopAsync"/>.
    /// </remarks>
    public async Task StopAsync()
    {
        if (!IsListening)
        {
            return;
        }

        IsListening = false;

        var cts = _cts;
        _cts = null;
        cts?.Cancel();

        // Dispose JsonRpc to break out of the Completion await
        _jsonRpc?.Dispose();
        _pipeServer?.Dispose();

        var listenerTask = _listenerTask;
        _listenerTask = null;

        var listenerStopped = true;

        if (listenerTask != null)
        {
            try
            {
                // Use a timeout to prevent hanging forever
                var timeoutTask = Task.Delay(ListenerStopTimeoutMs);
                var completedTask = await Task.WhenAny(listenerTask, timeoutTask).ConfigureAwait(false);
                listenerStopped = completedTask != timeoutTask;
            }
            catch (OperationCanceledException)
            {
                // Expected
            }
            catch (Exception)
            {
                // Ignore other exceptions during shutdown
            }
        }

        // Only dispose the token source once nothing can still be observing the token;
        // disposing it out from under a running listener throws inside that loop.
        if (listenerStopped)
        {
            cts?.Dispose();
        }
    }

    /// <remarks>
    /// <see cref="StopAsync"/> never resumes on the caller's synchronization context, so this
    /// blocking wait cannot deadlock the UI thread during package disposal (issue #97). The
    /// timeout is a second line of defence.
    /// </remarks>
    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _disposed = true;

        try
        {
            // VSTHRD002: IDisposable.Dispose cannot be async. Safe for the same reasons as the
            // wait in MCPServerPackage.Dispose — no synchronization context is captured anywhere
            // in StopAsync — and bounded by a timeout besides.
#pragma warning disable VSTHRD002
            Task.Run(() => StopAsync()).Wait(DisposeTimeoutMs);
#pragma warning restore VSTHRD002
        }
        catch (Exception)
        {
            // Disposal must not throw during Visual Studio shutdown.
        }
    }

    public async Task<List<ToolInfo>> GetAvailableToolsAsync()
    {
        if (_serverProxy == null)
        {
            return new List<ToolInfo>();
        }

        return await _serverProxy.GetAvailableToolsAsync();
    }

    public async Task RequestShutdownAsync()
    {
        if (_serverProxy != null)
        {
            try
            {
                await _serverProxy.ShutdownAsync();
            }
            catch
            {
            }
        }
    }

    public Task<SolutionInfo?> GetSolutionInfoAsync() => _vsService.GetSolutionInfoAsync();
    public Task<bool> OpenSolutionAsync(string path) => _vsService.OpenSolutionAsync(path);
    public Task CloseSolutionAsync(bool saveFirst) => _vsService.CloseSolutionAsync(saveFirst);
    public Task<List<ProjectInfo>> GetProjectsAsync() => _vsService.GetProjectsAsync();
    public Task<List<DocumentInfo>> GetOpenDocumentsAsync() => _vsService.GetOpenDocumentsAsync();
    public Task<DocumentInfo?> GetActiveDocumentAsync() => _vsService.GetActiveDocumentAsync();
    public Task<bool> OpenDocumentAsync(string path) => _vsService.OpenDocumentAsync(path);
    public Task<FileCreateResult> CreateFileAsync(string path, string? content = null) => _vsService.CreateFileAsync(path, content);
    public Task<bool> CreateFolderAsync(string path) => _vsService.CreateFolderAsync(path);
    public Task<bool> CloseDocumentAsync(string path, bool save) => _vsService.CloseDocumentAsync(path, save);
    public Task<bool> SaveDocumentAsync(string path) => _vsService.SaveDocumentAsync(path);
    public Task<bool> RunCodeCleanupAsync(string path) => _vsService.RunCodeCleanupAsync(path);
    public Task<string?> ReadDocumentAsync(string path) => _vsService.ReadDocumentAsync(path);
    public Task<bool> WriteDocumentAsync(string path, string content) => _vsService.WriteDocumentAsync(path, content);
    public Task<SelectionInfo?> GetSelectionAsync() => _vsService.GetSelectionAsync();
    public Task<bool> SetSelectionAsync(string path, int startLine, int startColumn, int endLine, int endColumn)
        => _vsService.SetSelectionAsync(path, startLine, startColumn, endLine, endColumn);
    public Task<bool> InsertTextAsync(string text) => _vsService.InsertTextAsync(text);
    public Task<int> ReplaceTextAsync(string oldText, string newText) => _vsService.ReplaceTextAsync(oldText, newText);
    public Task<bool> GoToLineAsync(int line) => _vsService.GoToLineAsync(line);
    public Task<List<FindResult>> FindAsync(string searchText, bool matchCase, bool wholeWord)
        => _vsService.FindAsync(searchText, matchCase, wholeWord);
    public Task<bool> BuildSolutionAsync() => _vsService.BuildSolutionAsync();
    public Task<bool> BuildProjectAsync(string projectName) => _vsService.BuildProjectAsync(projectName);
    public Task<bool> CleanSolutionAsync() => _vsService.CleanSolutionAsync();
    public Task<bool> CancelBuildAsync() => _vsService.CancelBuildAsync();
    public Task<BuildStatus> GetBuildStatusAsync() => _vsService.GetBuildStatusAsync();
    public Task<BuildConfigurationInfo> GetBuildConfigurationAsync() => _vsService.GetBuildConfigurationAsync();
    public Task<bool> SetBuildConfigurationAsync(string configuration, string platform)
        => _vsService.SetBuildConfigurationAsync(configuration, platform);

    public Task<List<SymbolInfo>> GetDocumentSymbolsAsync(string path) => _vsService.GetDocumentSymbolsAsync(path);
    public Task<WorkspaceSymbolResult> SearchWorkspaceSymbolsAsync(string query, int maxResults = 100)
        => _vsService.SearchWorkspaceSymbolsAsync(query, maxResults);
    public Task<DefinitionResult> GoToDefinitionAsync(string path, int line, int column)
        => _vsService.GoToDefinitionAsync(path, line, column);
    public Task<ReferencesResult> FindReferencesAsync(string path, int line, int column, int maxResults = 100)
        => _vsService.FindReferencesAsync(path, line, column, maxResults);

    public Task<DebuggerStatus> GetDebuggerStatusAsync() => _vsService.GetDebuggerStatusAsync();
    public Task<string?> GetStartupProjectAsync() => _vsService.GetStartupProjectAsync();
    public Task<bool> SetStartupProjectAsync(string projectName) => _vsService.SetStartupProjectAsync(projectName);
    public Task<bool> DebugLaunchAsync() => _vsService.DebugLaunchAsync();
    public Task<LaunchProjectResult> DebugLaunchProjectAsync(string projectName, bool noDebug) => _vsService.DebugLaunchProjectAsync(projectName, noDebug);
    public Task<bool> DebugLaunchWithoutDebuggingAsync() => _vsService.DebugLaunchWithoutDebuggingAsync();
    public Task<bool> DebugContinueAsync() => _vsService.DebugContinueAsync();
    public Task<bool> DebugBreakAsync() => _vsService.DebugBreakAsync();
    public Task<bool> DebugStopAsync() => _vsService.DebugStopAsync();
    public Task<bool> DebugStepOverAsync() => _vsService.DebugStepOverAsync();
    public Task<bool> DebugStepIntoAsync() => _vsService.DebugStepIntoAsync();
    public Task<bool> DebugStepOutAsync() => _vsService.DebugStepOutAsync();

    public Task<bool> DebugAddBreakpointAsync(
        string file,
        int line,
        string? condition = null,
        BreakpointConditionType conditionType = BreakpointConditionType.WhenTrue,
        int? hitCount = null,
        BreakpointHitCountType hitCountType = BreakpointHitCountType.None)
        => _vsService.DebugAddBreakpointAsync(file, line, condition, conditionType, hitCount, hitCountType);
    public Task<bool> DebugSetBreakpointEnabledAsync(string file, int line, bool enabled)
        => _vsService.DebugSetBreakpointEnabledAsync(file, line, enabled);
    public Task<bool> DebugRemoveBreakpointAsync(string file, int line) => _vsService.DebugRemoveBreakpointAsync(file, line);
    public Task<List<BreakpointInfo>> DebugGetBreakpointsAsync() => _vsService.DebugGetBreakpointsAsync();
    public Task<List<LocalVariableInfo>> DebugGetLocalsAsync() => _vsService.DebugGetLocalsAsync();
    public Task<ExpressionResult> DebugEvaluateExpressionAsync(string expression) => _vsService.DebugEvaluateExpressionAsync(expression);
    public Task<bool> DebugSetVariableValueAsync(string variableName, string value) => _vsService.DebugSetVariableValueAsync(variableName, value);
    public Task<List<CallStackFrameInfo>> DebugGetCallStackAsync() => _vsService.DebugGetCallStackAsync();

    public Task<ErrorListResult> GetErrorListAsync(ErrorListQuery query) => _vsService.GetErrorListAsync(query);
    public Task<OutputReadResult> ReadOutputPaneAsync(string paneIdentifier) => _vsService.ReadOutputPaneAsync(paneIdentifier);
    public Task<bool> WriteOutputPaneAsync(string paneIdentifier, string message, bool activate = false)
        => _vsService.WriteOutputPaneAsync(paneIdentifier, message, activate);
    public Task<List<OutputPaneInfo>> GetOutputPanesAsync() => _vsService.GetOutputPanesAsync();

    public Task<bool> RunAllTestsAsync() => _vsService.RunAllTestsAsync();
    public Task<bool> DebugAllTestsAsync() => _vsService.DebugAllTestsAsync();
    public Task<TestTargetResult> RunTestsInContextAsync(string target, bool debug)
        => _vsService.RunTestsInContextAsync(target, debug);
    public Task<TestExplorerTestListResult> GetTestExplorerTestsAsync(string? filter, string? state, int maxResults = 200)
        => _vsService.GetTestExplorerTestsAsync(filter, state, maxResults);
    public Task<TestExplorerTestResultsResult> GetTestExplorerResultsAsync(
        List<string>? testIds,
        string? filter,
        bool failedOnly = true,
        int maxResults = 100)
        => _vsService.GetTestExplorerResultsAsync(testIds, filter, failedOnly, maxResults);
    public Task<TestExplorerSelectionResult> RunSelectedTestsAsync(List<string> testIds, bool debug)
        => _vsService.RunSelectedTestsAsync(testIds, debug);
    public Task<bool> CancelTestRunAsync() => _vsService.CancelTestRunAsync();
    public Task<TestRunStatus> GetTestRunStatusAsync() => _vsService.GetTestRunStatusAsync();
    public Task<TestStats> GetTestStatsAsync() => _vsService.GetTestStatsAsync();
    public Task<TestResultsReport> GetTestResultsAsync(TestResultsQuery query)
        => _vsService.GetTestResultsAsync(query);

    public Task<CoverageRunResult> AnalyzeCodeCoverageAsync() => _vsService.AnalyzeCodeCoverageAsync();
    public Task<bool> ShowCoverageResultsAsync() => _vsService.ShowCoverageResultsAsync();
    public Task<CoverageReportResult> GetCoverageReportAsync(string? coverageFile, string? detail, string? filter)
        => _vsService.GetCoverageReportAsync(coverageFile, detail, filter);

    public Task<TerminalResult> CreateTerminalAsync(string? name, string? workingDirectory, bool activate = true)
        => _vsService.CreateTerminalAsync(name, workingDirectory, activate);
    public Task<TerminalResult> RunInTerminalAsync(string? terminalId, string? name, string? workingDirectory, string command, int waitMilliseconds, bool activate = true)
        => _vsService.RunInTerminalAsync(terminalId, name, workingDirectory, command, waitMilliseconds, activate);
    public Task<TerminalListResult> GetTerminalsAsync() => _vsService.GetTerminalsAsync();
    public Task<bool> ShowTerminalAsync(string terminalId) => _vsService.ShowTerminalAsync(terminalId);
    public Task<bool> CloseTerminalAsync(string terminalId) => _vsService.CloseTerminalAsync(terminalId);
    public Task<bool> CloseAllTerminalsAsync() => _vsService.CloseAllTerminalsAsync();

    public Task<List<WindowInfo>> GetWindowsAsync() => _vsService.GetWindowsAsync();
    public Task<bool> ActivateWindowAsync(string caption) => _vsService.ActivateWindowAsync(caption);
    public Task<bool> ShowToolWindowAsync(string name) => _vsService.ShowToolWindowAsync(name);
    public Task<bool> HideToolWindowAsync(string caption) => _vsService.HideToolWindowAsync(caption);

    public Task<DialogListResult> GetDialogsAsync() => _vsService.GetDialogsAsync();
    public Task<DialogResponseResult> RespondToDialogAsync(string button, string? dialogId)
        => _vsService.RespondToDialogAsync(button, dialogId);
    public Task<bool> HasBlockingDialogsAsync() => _vsService.HasBlockingDialogsAsync();
}

