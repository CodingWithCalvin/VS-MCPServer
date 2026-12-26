using System;
using System.Collections.Generic;
using System.ComponentModel.Composition;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using CodingWithCalvin.MCPServer.Shared.Models;
using CodingWithCalvin.Otel4Vsix;
using EnvDTE;
using EnvDTE80;
using Microsoft.ServiceHub.Framework;
using Microsoft.VisualStudio;
using Microsoft.VisualStudio.ComponentModelHost;
using Microsoft.VisualStudio.Editor;
using Microsoft.VisualStudio.Shell;
using Microsoft.VisualStudio.Shell.Interop;
using Microsoft.VisualStudio.Shell.ServiceBroker;
using Microsoft.VisualStudio.Shell.TableManager;
using Microsoft.VisualStudio.Shell.TableControl;
using Microsoft.VisualStudio.TextManager.Interop;

namespace CodingWithCalvin.MCPServer.Services;

[Export(typeof(IVisualStudioService))]
[PartCreationPolicy(CreationPolicy.Shared)]
public class VisualStudioService : IVisualStudioService, IDisposable
{
    private IServiceProvider? _serviceProvider;

    private IServiceProvider ServiceProvider =>
        _serviceProvider ??= MCPServerPackage.Instance as IServiceProvider
            ?? throw new InvalidOperationException("Package not initialized");

    private async Task<DTE2> GetDteAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        return ServiceProvider.GetService(typeof(DTE)) as DTE2
            ?? throw new InvalidOperationException("Could not get DTE service");
    }

    private static string NormalizePath(string path)
    {
        return Path.GetFullPath(path.Replace('/', '\\'));
    }

    internal static dbgBreakpointConditionType ToDteConditionType(BreakpointConditionType conditionType) =>
        conditionType switch
        {
            BreakpointConditionType.WhenTrue => dbgBreakpointConditionType.dbgBreakpointConditionTypeWhenTrue,
            BreakpointConditionType.WhenChanged => dbgBreakpointConditionType.dbgBreakpointConditionTypeWhenChanged,
            _ => throw new ArgumentOutOfRangeException(nameof(conditionType))
        };

    internal static dbgHitCountType ToDteHitCountType(BreakpointHitCountType hitCountType) =>
        hitCountType switch
        {
            BreakpointHitCountType.None => dbgHitCountType.dbgHitCountTypeNone,
            BreakpointHitCountType.Equal => dbgHitCountType.dbgHitCountTypeEqual,
            BreakpointHitCountType.GreaterOrEqual => dbgHitCountType.dbgHitCountTypeGreaterOrEqual,
            BreakpointHitCountType.Multiple => dbgHitCountType.dbgHitCountTypeMultiple,
            _ => throw new ArgumentOutOfRangeException(nameof(hitCountType))
        };

    internal static string GetConditionTypeName(dbgBreakpointConditionType conditionType) =>
        conditionType switch
        {
            dbgBreakpointConditionType.dbgBreakpointConditionTypeWhenTrue => "whenTrue",
            dbgBreakpointConditionType.dbgBreakpointConditionTypeWhenChanged => "whenChanged",
            _ => conditionType.ToString()
        };

    internal static string GetHitCountTypeName(dbgHitCountType hitCountType) =>
        hitCountType switch
        {
            dbgHitCountType.dbgHitCountTypeNone => "none",
            dbgHitCountType.dbgHitCountTypeEqual => "equal",
            dbgHitCountType.dbgHitCountTypeGreaterOrEqual => "greaterOrEqual",
            dbgHitCountType.dbgHitCountTypeMultiple => "multiple",
            _ => hitCountType.ToString()
        };

    internal static bool IsValidBreakpointConfiguration(
        int line,
        int? hitCount,
        BreakpointHitCountType hitCountType) =>
        line > 0
        && (hitCountType == BreakpointHitCountType.None
            ? !hitCount.HasValue
            : hitCount.HasValue && hitCount.Value > 0);

    internal static bool MatchesBuildConfiguration(
        string candidateConfiguration,
        string candidatePlatform,
        string configuration,
        string platform) =>
        string.Equals(candidateConfiguration, configuration, StringComparison.OrdinalIgnoreCase)
        && string.Equals(candidatePlatform, platform, StringComparison.OrdinalIgnoreCase);

    private static string DetectLineEnding(string content)
    {
        if (content.Contains("\r\n")) return "\r\n";
        if (content.Contains("\r")) return "\r";
        if (content.Contains("\n")) return "\n";
        return Environment.NewLine;
    }

    private static string NormalizeToLineEnding(string content, string lineEnding)
    {
        return content.Replace("\r\n", "\n").Replace("\r", "\n").Replace("\n", lineEnding);
    }

    private string? TryGetVsDocumentLineEnding(string documentPath)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        try
        {
            var componentModel = ServiceProvider.GetService(typeof(SComponentModel)) as IComponentModel;
            if (componentModel == null) return null;

            var editorAdapters = componentModel.GetService<IVsEditorAdaptersFactoryService>();
            if (editorAdapters == null) return null;

            var rdt = ServiceProvider.GetService(typeof(SVsRunningDocumentTable)) as IVsRunningDocumentTable;
            if (rdt == null) return null;

            rdt.FindAndLockDocument(
                (uint)_VSRDTFLAGS.RDT_NoLock,
                NormalizePath(documentPath),
                out _,
                out _,
                out IntPtr punkDocData,
                out _);

            if (punkDocData == IntPtr.Zero) return null;

            try
            {
                var vsTextBuffer = Marshal.GetObjectForIUnknown(punkDocData) as IVsTextBuffer;
                if (vsTextBuffer == null) return null;

                var textBuffer = editorAdapters.GetDataBuffer(vsTextBuffer);
                if (textBuffer == null) return null;

                var snapshot = textBuffer.CurrentSnapshot;
                if (snapshot.LineCount > 0)
                {
                    var lineBreak = snapshot.GetLineFromLineNumber(0).GetLineBreakText();
                    if (!string.IsNullOrEmpty(lineBreak))
                        return lineBreak;
                }
            }
            finally
            {
                Marshal.Release(punkDocData);
            }
        }
        catch
        {
            // ignored — fall back to content scan
        }

        return null;
    }

    private static bool PathsEqual(string path1, string path2)
    {
        return NormalizePath(path1).Equals(NormalizePath(path2), StringComparison.OrdinalIgnoreCase);
    }

    public async Task<SolutionInfo?> GetSolutionInfoAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        if (dte.Solution == null || string.IsNullOrEmpty(dte.Solution.FullName))
        {
            return null;
        }

        return new SolutionInfo
        {
            Name = Path.GetFileNameWithoutExtension(dte.Solution.FullName),
            Path = dte.Solution.FullName,
            IsOpen = dte.Solution.IsOpen
        };
    }

    public async Task<bool> OpenSolutionAsync(string path)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("OpenSolution");

        var normalizedPath = NormalizePath(path);

        if (!File.Exists(normalizedPath))
        {
            activity?.SetStatus(ActivityStatusCode.Error, "Solution file not found");
            return false;
        }

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        // EnvDTE's Solution.Open() is synchronous and can take a long time for large
        // solutions. Awaiting it here would block this RPC call (and the calling MCP client)
        // until the whole solution finishes loading, which can exceed client timeouts and
        // surface as "An error occurred invoking 'solution_open'" even though the solution is
        // loading normally. Fire the load off without waiting for it to finish; callers can
        // poll solution_info to observe when the new solution becomes available.
        _ = Task.Run(async () =>
        {
            using var loadActivity = VsixTelemetry.Tracer.StartActivity("OpenSolution.Load");
            try
            {
                await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
                dte.Solution.Open(normalizedPath);
            }
            catch (Exception ex)
            {
                loadActivity?.SetStatus(ActivityStatusCode.Error, ex.Message);
                loadActivity?.RecordException(ex);
            }
        });

        return true;
    }

    public async Task CloseSolutionAsync(bool saveFirst = true)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        dte.Solution.Close(saveFirst);
    }

    public async Task<List<ProjectInfo>> GetProjectsAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var projects = new List<ProjectInfo>();

        if (dte.Solution == null)
        {
            return projects;
        }

        foreach (EnvDTE.Project project in dte.Solution.Projects)
        {
            CollectProjects(project, projects);
        }

        return projects;
    }

    private static void CollectProjects(EnvDTE.Project project, List<ProjectInfo> projects)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        try
        {
            if (project.Kind == ProjectKinds.vsProjectKindSolutionFolder)
            {
                if (project.ProjectItems != null)
                {
                    foreach (ProjectItem item in project.ProjectItems)
                    {
                        if (item.SubProject != null)
                        {
                            CollectProjects(item.SubProject, projects);
                        }
                    }
                }
            }
            else
            {
                projects.Add(new ProjectInfo
                {
                    Name = project.Name,
                    Path = project.FullName,
                    Kind = project.Kind
                });
            }
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
        }
    }

    public async Task<List<DocumentInfo>> GetOpenDocumentsAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var documents = new List<DocumentInfo>();

        foreach (Document doc in dte.Documents)
        {
            try
            {
                documents.Add(new DocumentInfo
                {
                    Name = doc.Name,
                    Path = doc.FullName,
                    IsSaved = doc.Saved
                });
            }
            catch (Exception ex)
            {
                VsixTelemetry.TrackException(ex);
            }
        }

        return documents;
    }

    public async Task<DocumentInfo?> GetActiveDocumentAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        var doc = dte.ActiveDocument;
        if (doc == null)
        {
            return null;
        }

        return new DocumentInfo
        {
            Name = doc.Name,
            Path = doc.FullName,
            IsSaved = doc.Saved
        };
    }

    public async Task<FileCreateResult> CreateFileAsync(string path, string? content = null)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("CreateFile");

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        
        try
        {
            // Normalize the path
            var normalizedPath = NormalizePath(path);
            
            // Check if file already exists
            bool fileExists = File.Exists(normalizedPath);
            
            if (!fileExists)
            {
                // Create parent directories if they don't exist
                var directory = Path.GetDirectoryName(normalizedPath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }
                
                // Write initial content (or empty file) - using sync version for .NET Framework 4.8 compatibility
                File.WriteAllText(normalizedPath, content ?? string.Empty);
            }
            
            // Open the file in Visual Studio
            var dte = await GetDteAsync();
            dte.ItemOperations.OpenFile(normalizedPath);
            
            return new FileCreateResult
            {
                Success = true,
                Path = normalizedPath,
                CreatedNew = !fileExists
            };
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            
            return new FileCreateResult
            {
                Success = false,
                ErrorMessage = ex.Message
            };
        }
    }
    
    public async Task<bool> CreateFolderAsync(string path)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("CreateFolder");

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        
        try
        {
            // Normalize the path
            var normalizedPath = NormalizePath(path);
            
            if (Directory.Exists(normalizedPath))
            {
                return true;
            }
            
            Directory.CreateDirectory(normalizedPath);
            return true;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public async Task<bool> OpenDocumentAsync(string path)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("OpenDocument");

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        try
        {
            dte.ItemOperations.OpenFile(path);
            return true;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public async Task<bool> CloseDocumentAsync(string path, bool save = true)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        foreach (Document doc in dte.Documents)
        {
            try
            {
                if (PathsEqual(doc.FullName, path))
                {
                    doc.Close(save ? vsSaveChanges.vsSaveChangesYes : vsSaveChanges.vsSaveChangesNo);
                    return true;
                }
            }
            catch (Exception ex)
            {
                VsixTelemetry.TrackException(ex);
            }
        }

        return false;
    }

    public async Task<bool> SaveDocumentAsync(string path)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        foreach (Document doc in dte.Documents)
        {
            try
            {
                if (PathsEqual(doc.FullName, path))
                {
                    doc.Save();
                    return true;
                }
            }
            catch (Exception ex)
            {
                VsixTelemetry.TrackException(ex);
            }
        }

        return false;
    }

    public async Task<bool> RunCodeCleanupAsync(string path)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        foreach (Document doc in dte.Documents)
        {
            try
            {
                if (PathsEqual(doc.FullName, path))
                {
                    doc.Activate();
                    dte.ExecuteCommand("EditorContextMenus.FileHealthIndicator.RunDefaultCodeCleanup");
                    return true;
                }
            }
            catch (Exception ex)
            {
                VsixTelemetry.TrackException(ex);
            }
        }

        return false;
    }

    public async Task<string?> ReadDocumentAsync(string path)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        foreach (Document doc in dte.Documents)
        {
            try
            {
                if (PathsEqual(doc.FullName, path))
                {
                    var textDoc = doc.Object("TextDocument") as TextDocument;
                    if (textDoc != null)
                    {
                        var editPoint = textDoc.StartPoint.CreateEditPoint();
                        return editPoint.GetText(textDoc.EndPoint);
                    }
                }
            }
            catch (Exception ex)
            {
                VsixTelemetry.TrackException(ex);
            }
        }

        if (File.Exists(path))
        {
            return await Task.Run(() => File.ReadAllText(path));
        }

        return null;
    }

    public async Task<bool> WriteDocumentAsync(string path, string content)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        foreach (Document doc in dte.Documents)
        {
            try
            {
                if (PathsEqual(doc.FullName, path))
                {
                    var textDoc = doc.Object("TextDocument") as TextDocument;
                    if (textDoc != null)
                    {
                        var editPoint = textDoc.StartPoint.CreateEditPoint();
                        var existingContent = editPoint.GetText(textDoc.EndPoint);
                        var lineEnding = TryGetVsDocumentLineEnding(doc.FullName) ?? DetectLineEnding(existingContent);
                        var normalizedContent = NormalizeToLineEnding(content, lineEnding);
                        editPoint = textDoc.StartPoint.CreateEditPoint();
                        editPoint.Delete(textDoc.EndPoint);
                        editPoint.Insert(normalizedContent);
                        return true;
                    }
                }
            }
            catch (Exception ex)
            {
                VsixTelemetry.TrackException(ex);
            }
        }

        return false;
    }

    public async Task<SelectionInfo?> GetSelectionAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        var doc = dte.ActiveDocument;
        if (doc == null)
        {
            return null;
        }

        var textDoc = doc.Object("TextDocument") as TextDocument;
        if (textDoc == null)
        {
            return null;
        }

        var selection = textDoc.Selection;
        return new SelectionInfo
        {
            Text = selection.Text,
            StartLine = selection.TopLine,
            StartColumn = selection.TopPoint.DisplayColumn,
            EndLine = selection.BottomLine,
            EndColumn = selection.BottomPoint.DisplayColumn,
            DocumentPath = doc.FullName
        };
    }

    public async Task<bool> SetSelectionAsync(string path, int startLine, int startColumn, int endLine, int endColumn)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        foreach (Document doc in dte.Documents)
        {
            try
            {
                if (PathsEqual(doc.FullName, path))
                {
                    var textDoc = doc.Object("TextDocument") as TextDocument;
                    if (textDoc != null)
                    {
                        textDoc.Selection.MoveToLineAndOffset(startLine, startColumn);
                        textDoc.Selection.MoveToLineAndOffset(endLine, endColumn, true);
                        return true;
                    }
                }
            }
            catch (Exception ex)
            {
                VsixTelemetry.TrackException(ex);
            }
        }

        return false;
    }

    public async Task<bool> InsertTextAsync(string text)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        var doc = dte.ActiveDocument;
        if (doc == null)
        {
            return false;
        }

        var textDoc = doc.Object("TextDocument") as TextDocument;
        if (textDoc == null)
        {
            return false;
        }

        var lineEnding = TryGetVsDocumentLineEnding(doc.FullName);
        if (lineEnding == null)
        {
            var samplePoint = textDoc.StartPoint.CreateEditPoint();
            var sample = samplePoint.GetLines(1, Math.Min(textDoc.EndPoint.Line + 1, 3));
            lineEnding = DetectLineEnding(sample);
        }

        textDoc.Selection.Insert(NormalizeToLineEnding(text, lineEnding));
        return true;
    }

    public async Task<int> ReplaceTextAsync(string oldText, string newText)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        var doc = dte.ActiveDocument;
        if (doc == null)
        {
            return 0;
        }

        var textDoc = doc.Object("TextDocument") as TextDocument;
        if (textDoc == null)
        {
            return 0;
        }

        var contentPoint = textDoc.StartPoint.CreateEditPoint();
        var existingContent = contentPoint.GetText(textDoc.EndPoint);
        var lineEnding = TryGetVsDocumentLineEnding(doc.FullName) ?? DetectLineEnding(existingContent);
        var normalizedOldText = NormalizeToLineEnding(oldText, lineEnding);
        var normalizedNewText = NormalizeToLineEnding(newText, lineEnding);

        var count = 0;
        var searchPoint = textDoc.StartPoint.CreateEditPoint();
        EditPoint? matchEnd = null;

        while (searchPoint.FindPattern(normalizedOldText, (int)vsFindOptions.vsFindOptionsMatchCase, ref matchEnd))
        {
            count++;
            searchPoint = matchEnd;
        }

        if (count > 0)
        {
            TextRanges? tags = null;
            textDoc.ReplacePattern(normalizedOldText, normalizedNewText, (int)vsFindOptions.vsFindOptionsMatchCase, ref tags);
        }

        return count;
    }

    public async Task<bool> GoToLineAsync(int line)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        var doc = dte.ActiveDocument;
        if (doc == null)
        {
            return false;
        }

        var textDoc = doc.Object("TextDocument") as TextDocument;
        if (textDoc == null)
        {
            return false;
        }

        textDoc.Selection.GotoLine(line);
        return true;
    }

    public async Task<List<FindResult>> FindAsync(string searchText, bool matchCase = false, bool wholeWord = false)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var results = new List<FindResult>();

        var doc = dte.ActiveDocument;
        if (doc == null)
        {
            return results;
        }

        var textDoc = doc.Object("TextDocument") as TextDocument;
        if (textDoc == null)
        {
            return results;
        }

        var editPoint = textDoc.StartPoint.CreateEditPoint();
        var content = editPoint.GetText(textDoc.EndPoint);
        var comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;

        var lines = content.Split('\n');
        for (int i = 0; i < lines.Length; i++)
        {
            var line = lines[i];
            var index = 0;
            while ((index = line.IndexOf(searchText, index, comparison)) >= 0)
            {
                results.Add(new FindResult
                {
                    Line = i + 1,
                    Column = index + 1,
                    Text = line.Trim(),
                    DocumentPath = doc.FullName
                });
                index += searchText.Length;
            }
        }

        return results;
    }

    public async Task<bool> BuildSolutionAsync()
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("BuildSolution");

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        try
        {
            dte.Solution.SolutionBuild.Build(false);
            return true;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public async Task<bool> BuildProjectAsync(string projectName)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("BuildProject");

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        try
        {
            var config = dte.Solution.SolutionBuild.ActiveConfiguration.Name;
            var normalizedPath = NormalizePath(projectName);
            dte.Solution.SolutionBuild.BuildProject(config, normalizedPath, false);
            return true;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public async Task<bool> CleanSolutionAsync()
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("CleanSolution");

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        try
        {
            dte.Solution.SolutionBuild.Clean(false);
            return true;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public async Task<bool> CancelBuildAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        if (dte.Solution.SolutionBuild.BuildState != vsBuildState.vsBuildStateInProgress)
        {
            return false;
        }

        dte.ExecuteCommand("Build.Cancel");
        return true;
    }

    public async Task<BuildStatus> GetBuildStatusAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        var buildState = dte.Solution.SolutionBuild.BuildState;

        if (buildState == vsBuildState.vsBuildStateNotStarted)
        {
            return new BuildStatus
            {
                State = "NoBuildPerformed",
                FailedProjects = 0
            };
        }

        var lastInfo = dte.Solution.SolutionBuild.LastBuildInfo;

        return new BuildStatus
        {
            State = buildState switch
            {
                vsBuildState.vsBuildStateInProgress => "InProgress",
                vsBuildState.vsBuildStateDone => "Done",
                _ => "Unknown"
            },
            FailedProjects = lastInfo
        };
    }

    public async Task<BuildConfigurationInfo> GetBuildConfigurationAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        if (!dte.Solution.IsOpen)
        {
            return new BuildConfigurationInfo();
        }

        var solutionBuild = dte.Solution.SolutionBuild;
        var activeConfiguration = solutionBuild.ActiveConfiguration;

        var result = new BuildConfigurationInfo
        {
            ActiveConfiguration = activeConfiguration?.Name ?? string.Empty,
            ActivePlatform = (activeConfiguration as SolutionConfiguration2)?.PlatformName ?? string.Empty
        };

        foreach (SolutionConfiguration solutionConfiguration in solutionBuild.SolutionConfigurations)
        {
            if (solutionConfiguration is SolutionConfiguration2 configuration)
            {
                result.AvailableConfigurations.Add(new BuildConfiguration
                {
                    Configuration = configuration.Name,
                    Platform = configuration.PlatformName
                });
            }
        }

        return result;
    }

    public async Task<bool> SetBuildConfigurationAsync(string configuration, string platform)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("SetBuildConfiguration");

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        if (!dte.Solution.IsOpen
            || string.IsNullOrWhiteSpace(configuration)
            || string.IsNullOrWhiteSpace(platform))
        {
            return false;
        }

        var solutionBuild = dte.Solution.SolutionBuild;

        if (solutionBuild.BuildState == vsBuildState.vsBuildStateInProgress)
        {
            return false;
        }

        try
        {
            foreach (SolutionConfiguration solutionConfiguration in solutionBuild.SolutionConfigurations)
            {
                if (solutionConfiguration is SolutionConfiguration2 candidate
                    && MatchesBuildConfiguration(candidate.Name, candidate.PlatformName, configuration, platform))
                {
                    candidate.Activate();
                    return true;
                }
            }
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
        }

        return false;
    }

    public async Task<List<SymbolInfo>> GetDocumentSymbolsAsync(string path)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var symbols = new List<SymbolInfo>();

        if (dte.Solution == null)
        {
            return symbols;
        }

        var normalizedPath = NormalizePath(path);
        var projectItem = dte.Solution.FindProjectItem(normalizedPath);
        if (projectItem == null)
        {
            return symbols;
        }

        var fileCodeModel = projectItem.FileCodeModel;
        if (fileCodeModel == null)
        {
            return symbols;
        }

        ExtractSymbols(fileCodeModel.CodeElements, symbols, normalizedPath, string.Empty);
        return symbols;
    }

    private void ExtractSymbols(CodeElements elements, List<SymbolInfo> symbols, string filePath, string containerName)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        foreach (CodeElement element in elements)
        {
            try
            {
                var kind = MapElementKind(element.Kind);
                if (kind == SymbolKind.Unknown)
                {
                    if (element.Kind == vsCMElement.vsCMElementImportStmt ||
                        element.Kind == vsCMElement.vsCMElementAttribute ||
                        element.Kind == vsCMElement.vsCMElementParameter)
                    {
                        continue;
                    }
                }

                var startPoint = element.StartPoint;
                var endPoint = element.EndPoint;

                var symbolInfo = new SymbolInfo
                {
                    Name = element.Name,
                    FullName = element.FullName,
                    Kind = kind,
                    FilePath = filePath,
                    StartLine = startPoint.Line,
                    StartColumn = startPoint.LineCharOffset,
                    EndLine = endPoint.Line,
                    EndColumn = endPoint.LineCharOffset,
                    ContainerName = containerName
                };

                var childElements = GetChildElements(element);
                if (childElements != null && childElements.Count > 0)
                {
                    ExtractSymbols(childElements, symbolInfo.Children, filePath, element.Name);
                }

                symbols.Add(symbolInfo);
            }
            catch (Exception ex)
            {
                VsixTelemetry.TrackException(ex);
            }
        }
    }

    private static CodeElements? GetChildElements(CodeElement element)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        try
        {
            return element.Kind switch
            {
                vsCMElement.vsCMElementNamespace => ((CodeNamespace)element).Members,
                vsCMElement.vsCMElementClass => ((CodeClass)element).Members,
                vsCMElement.vsCMElementStruct => ((CodeStruct)element).Members,
                vsCMElement.vsCMElementInterface => ((CodeInterface)element).Members,
                vsCMElement.vsCMElementEnum => ((CodeEnum)element).Members,
                _ => null
            };
        }
        catch
        {
            return null;
        }
    }

    private static SymbolKind MapElementKind(vsCMElement kind) => kind switch
    {
        vsCMElement.vsCMElementNamespace => SymbolKind.Namespace,
        vsCMElement.vsCMElementClass => SymbolKind.Class,
        vsCMElement.vsCMElementStruct => SymbolKind.Struct,
        vsCMElement.vsCMElementInterface => SymbolKind.Interface,
        vsCMElement.vsCMElementEnum => SymbolKind.Enum,
        vsCMElement.vsCMElementFunction => SymbolKind.Function,
        vsCMElement.vsCMElementProperty => SymbolKind.Property,
        vsCMElement.vsCMElementVariable => SymbolKind.Field,
        vsCMElement.vsCMElementEvent => SymbolKind.Event,
        vsCMElement.vsCMElementDelegate => SymbolKind.Delegate,
        _ => SymbolKind.Unknown
    };

    public async Task<WorkspaceSymbolResult> SearchWorkspaceSymbolsAsync(string query, int maxResults = 100)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        if (dte.Solution == null || string.IsNullOrWhiteSpace(query) || maxResults < 1)
        {
            return new WorkspaceSymbolResult();
        }

        var search = new WorkspaceSymbolSearch(query, maxResults);

        foreach (EnvDTE.Project project in dte.Solution.Projects)
        {
            if (search.IsComplete)
            {
                break;
            }

            try
            {
                CollectProjectSymbols(project.ProjectItems, search);
            }
            catch (Exception ex)
            {
                VsixTelemetry.TrackException(ex);
            }
        }

        return search.ToResult();
    }

    private void CollectProjectSymbols(ProjectItems? items, WorkspaceSymbolSearch search)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        if (items == null)
        {
            return;
        }

        foreach (ProjectItem item in items)
        {
            if (search.IsComplete)
            {
                return;
            }

            try
            {
                var codeModel = item.FileCodeModel;
                if (codeModel != null)
                {
                    CollectCodeElements(codeModel.CodeElements, search, item.FileNames[1], string.Empty);
                }

				if (item.ProjectItems != null && item.ProjectItems.Count > 0)
				{
					CollectProjectSymbols(item.ProjectItems, search);
				}

				if (item.ContainingProject.Kind == ProjectKinds.vsProjectKindSolutionFolder && item.SubProject != null)
				{
					CollectProjectSymbols(item.SubProject.ProjectItems, search);
				}
			}
			catch (Exception ex)
            {
                VsixTelemetry.TrackException(ex);
            }
        }
    }

    /// <remarks>
    /// Checks <see cref="WorkspaceSymbolSearch.IsComplete"/> before every element, so the walk stops
    /// at the match that settles the result rather than at the end of the current file or type.
    /// </remarks>
    private void CollectCodeElements(CodeElements elements, WorkspaceSymbolSearch search, string filePath, string containerName)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        foreach (CodeElement element in elements)
        {
            if (search.IsComplete)
            {
                return;
            }

            try
            {
                var kind = MapElementKind(element.Kind);
                if (kind == SymbolKind.Unknown)
                {
                    continue;
                }

                if (search.Matches(element.Name, element.FullName))
                {
                    var startPoint = element.StartPoint;
                    var endPoint = element.EndPoint;

                    search.Add(new SymbolInfo
                    {
                        Name = element.Name,
                        FullName = element.FullName,
                        Kind = kind,
                        FilePath = filePath,
                        StartLine = startPoint.Line,
                        StartColumn = startPoint.LineCharOffset,
                        EndLine = endPoint.Line,
                        EndColumn = endPoint.LineCharOffset,
                        ContainerName = containerName
                    });
                }

                var childElements = GetChildElements(element);
                if (childElements != null)
                {
                    CollectCodeElements(childElements, search, filePath, element.Name);
                }
            }
            catch (Exception ex)
            {
                VsixTelemetry.TrackException(ex);
            }
        }
    }

    public async Task<DefinitionResult> GoToDefinitionAsync(string path, int line, int column)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var result = new DefinitionResult();

        try
        {
            var opened = await OpenDocumentAsync(path);
            if (!opened)
            {
                return result;
            }

            var doc = dte.ActiveDocument;
            if (doc == null)
            {
                return result;
            }

            var textDoc = doc.Object("TextDocument") as TextDocument;
            if (textDoc == null)
            {
                return result;
            }

            textDoc.Selection.MoveToLineAndOffset(line, column);

            var originalPath = doc.FullName;
            var originalLine = textDoc.Selection.ActivePoint.Line;

            dte.ExecuteCommand("Edit.GoToDefinition");

            await Task.Delay(100);

            var newDoc = dte.ActiveDocument;
            if (newDoc != null)
            {
                var newTextDoc = newDoc.Object("TextDocument") as TextDocument;
                if (newTextDoc != null)
                {
                    var newPath = newDoc.FullName;
                    var newLine = newTextDoc.Selection.ActivePoint.Line;
                    var newColumn = newTextDoc.Selection.ActivePoint.LineCharOffset;

                    if (!PathsEqual(newPath, originalPath) || newLine != originalLine)
                    {
                        result.Found = true;
                        result.SymbolName = GetWordAtPosition(textDoc, line, column);

                        var editPoint = newTextDoc.StartPoint.CreateEditPoint();
                        editPoint.MoveToLineAndOffset(newLine, 1);
                        var lineText = editPoint.GetLines(newLine, newLine + 1).Trim();

                        result.Definitions.Add(new LocationInfo
                        {
                            FilePath = newPath,
                            Line = newLine,
                            Column = newColumn,
                            EndLine = newLine,
                            EndColumn = newColumn,
                            Preview = lineText
                        });
                    }
                }
            }
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
        }

        return result;
    }

    private static string GetWordAtPosition(TextDocument textDoc, int line, int column)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        try
        {
            var editPoint = textDoc.StartPoint.CreateEditPoint();
            editPoint.MoveToLineAndOffset(line, column);

            var startPoint = editPoint.CreateEditPoint();
            startPoint.WordLeft(1);
            var endPoint = editPoint.CreateEditPoint();
            endPoint.WordRight(1);

            return startPoint.GetText(endPoint).Trim();
        }
        catch
        {
            return string.Empty;
        }
    }

    public async Task<ReferencesResult> FindReferencesAsync(string path, int line, int column, int maxResults = 100)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var result = new ReferencesResult();

        try
        {
            var opened = await OpenDocumentAsync(path);
            if (!opened)
            {
                return result;
            }

            var doc = dte.ActiveDocument;
            if (doc == null)
            {
                return result;
            }

            var textDoc = doc.Object("TextDocument") as TextDocument;
            if (textDoc == null)
            {
                return result;
            }

            textDoc.Selection.MoveToLineAndOffset(line, column);
            var symbolName = GetWordAtPosition(textDoc, line, column);

            if (string.IsNullOrWhiteSpace(symbolName))
            {
                return result;
            }

            result.SymbolName = symbolName;

            var references = await FindInSolutionAsync(dte, symbolName, maxResults);
            result.References = references;
            result.TotalCount = references.Count;
            result.Found = references.Count > 0;
            result.Truncated = references.Count >= maxResults;
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
        }

        return result;
    }

    private async Task<List<LocationInfo>> FindInSolutionAsync(DTE2 dte, string searchText, int maxResults)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

        var locations = new List<LocationInfo>();

        if (dte.Solution == null)
        {
            return locations;
        }

        foreach (EnvDTE.Project project in dte.Solution.Projects)
        {
            try
            {
                await SearchProjectItemsAsync(project.ProjectItems, searchText, locations, maxResults);
                if (locations.Count >= maxResults)
                {
                    break;
                }
            }
            catch (Exception ex)
            {
                VsixTelemetry.TrackException(ex);
            }
        }

        return locations;
    }

    private async Task SearchProjectItemsAsync(ProjectItems? items, string searchText, List<LocationInfo> locations, int maxResults)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

        if (items == null || locations.Count >= maxResults)
        {
            return;
        }

        foreach (ProjectItem item in items)
        {
            try
            {
                if (item.FileNames[1] is string filePath &&
                    (filePath.EndsWith(".cs", StringComparison.OrdinalIgnoreCase) ||
                     filePath.EndsWith(".vb", StringComparison.OrdinalIgnoreCase)))
                {
                    var content = await Task.Run(() =>
                    {
                        if (File.Exists(filePath))
                        {
                            return File.ReadAllText(filePath);
                        }
                        return null;
                    });

                    if (content != null)
                    {
                        var lines = content.Split('\n');
                        for (int i = 0; i < lines.Length && locations.Count < maxResults; i++)
                        {
                            var lineText = lines[i];
                            var index = 0;
                            while ((index = lineText.IndexOf(searchText, index, StringComparison.Ordinal)) >= 0 &&
                                   locations.Count < maxResults)
                            {
                                if (IsWordBoundary(lineText, index, searchText.Length))
                                {
                                    locations.Add(new LocationInfo
                                    {
                                        FilePath = filePath,
                                        Line = i + 1,
                                        Column = index + 1,
                                        EndLine = i + 1,
                                        EndColumn = index + 1 + searchText.Length,
                                        Preview = lineText.Trim()
                                    });
                                }
                                index += searchText.Length;
                            }
                        }
                    }
                }

                if (item.ProjectItems != null && item.ProjectItems.Count > 0)
                {
                    await SearchProjectItemsAsync(item.ProjectItems, searchText, locations, maxResults);
                }
            }
            catch (Exception ex)
            {
                VsixTelemetry.TrackException(ex);
            }
        }
    }

    private static bool IsWordBoundary(string text, int start, int length)
    {
        var beforeOk = start == 0 || !char.IsLetterOrDigit(text[start - 1]);
        var afterOk = start + length >= text.Length || !char.IsLetterOrDigit(text[start + length]);
        return beforeOk && afterOk;
    }

    public async Task<DebuggerStatus> GetDebuggerStatusAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var debugger = (Debugger2)dte.Debugger;

        var status = new DebuggerStatus
        {
            Mode = debugger.CurrentMode switch
            {
                dbgDebugMode.dbgDesignMode => "Design",
                dbgDebugMode.dbgBreakMode => "Break",
                dbgDebugMode.dbgRunMode => "Run",
                _ => "Unknown"
            },
            IsDebugging = debugger.CurrentMode != dbgDebugMode.dbgDesignMode,
            LastBreakReason = debugger.LastBreakReason switch
            {
                dbgEventReason.dbgEventReasonNone => "None",
                dbgEventReason.dbgEventReasonBreakpoint => "Breakpoint",
                dbgEventReason.dbgEventReasonStep => "Step",
                dbgEventReason.dbgEventReasonUserBreak => "UserBreak",
                dbgEventReason.dbgEventReasonExceptionThrown => "ExceptionThrown",
                dbgEventReason.dbgEventReasonExceptionNotHandled => "ExceptionNotHandled",
                dbgEventReason.dbgEventReasonStopDebugging => "StopDebugging",
                dbgEventReason.dbgEventReasonGo => "Go",
                dbgEventReason.dbgEventReasonAttachProgram => "AttachProgram",
                dbgEventReason.dbgEventReasonDetachProgram => "DetachProgram",
                dbgEventReason.dbgEventReasonLaunchProgram => "LaunchProgram",
                dbgEventReason.dbgEventReasonEndProgram => "EndProgram",
                dbgEventReason.dbgEventReasonContextSwitch => "ContextSwitch",
                _ => "Unknown"
            }
        };

        try
        {
            if (debugger.DebuggedProcesses?.Count > 0)
            {
                var process = debugger.DebuggedProcesses.Item(1);
                status.CurrentProcessName = process.Name;
            }
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
        }

        try
        {
            if (debugger.CurrentMode == dbgDebugMode.dbgBreakMode && debugger.CurrentStackFrame != null)
            {
                var frame = (EnvDTE90a.StackFrame2)debugger.CurrentStackFrame;
                status.CurrentFunction = frame.FunctionName;
                status.CurrentFile = frame.FileName;
                status.CurrentLine = (int)frame.LineNumber;
            }
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
        }

        if (debugger.CurrentMode == dbgDebugMode.dbgBreakMode &&
            (debugger.LastBreakReason == dbgEventReason.dbgEventReasonBreakpoint ||
             debugger.LastBreakReason == dbgEventReason.dbgEventReasonStep))
        {
            var performanceCounters = MCPServerPackage.DebuggerPerformanceCounters;
            if (performanceCounters != null)
            {
                status.ElapsedMillisecondsSinceLastBreak = await performanceCounters.GetElapsedMillisecondsAsync();
            }
        }

        return status;
    }

    public async Task<string?> GetStartupProjectAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        try
        {
            if (dte.Solution?.SolutionBuild?.StartupProjects is not Array startupProjects
                || startupProjects.Length == 0)
            {
                return null;
            }

            if (startupProjects.GetValue(0) is not string uniqueName || string.IsNullOrEmpty(uniqueName))
            {
                return null;
            }

            // SolutionBuild stores the UniqueName, while project_list and the launch tools use the
            // display name. Translate it so the value can be passed straight back to either tool.
            if (dte.Solution.Projects != null)
            {
                foreach (EnvDTE.Project project in dte.Solution.Projects)
                {
                    var match = FindProjectByUniqueName(project, uniqueName);
                    if (match != null)
                    {
                        return match.Name;
                    }
                }
            }

            return uniqueName;
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return null;
        }
    }

    public async Task<bool> SetStartupProjectAsync(string projectName)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("SetStartupProject");

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        try
        {
            // SolutionBuild.StartupProjects only accepts a UniqueName. Resolve the display name that
            // project_list exposes, and keep accepting a UniqueName for callers that already have one.
            var targetProject = FindProject(dte.Solution, projectName);
            if (targetProject == null)
            {
                return false;
            }

            var uniqueName = targetProject.UniqueName;
            dte.Solution.SolutionBuild.StartupProjects = uniqueName;

            // An unresolvable value is ignored without raising an error, so read the saved value back.
            var saved = (dte.Solution.SolutionBuild.StartupProjects as Array)?.GetValue(0) as string;
            return string.Equals(saved, uniqueName, StringComparison.OrdinalIgnoreCase);
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public async Task<LaunchProjectResult> DebugLaunchProjectAsync(string projectName, bool noDebug)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("DebugLaunchProject");

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        try
        {
            if (dte.Solution == null)
            {
                return new LaunchProjectResult { Message = "No solution is open." };
            }

            var targetProject = FindProject(dte.Solution, projectName);
            if (targetProject == null)
            {
                return new LaunchProjectResult
                {
                    Message = $"No project named '{projectName}' is in the open solution. "
                        + "Use project_list to see the available names."
                };
            }

            if (dte.Debugger.CurrentMode != dbgDebugMode.dbgDesignMode)
            {
                return new LaunchProjectResult
                {
                    Message = "The debugger is already active. Stop the current debugging session first."
                };
            }

            // SDK-style projects do not implement IVsDebuggableProjectCfg, so a project cannot be
            // launched directly. The launch goes through the solution's startup project, which is
            // set to the requested project and left set (the command resolves it asynchronously).
            dte.Solution.SolutionBuild.StartupProjects = targetProject.UniqueName;

            var savedStartup = (dte.Solution.SolutionBuild.StartupProjects as Array)?.GetValue(0) as string;
            if (!string.Equals(savedStartup, targetProject.UniqueName, StringComparison.OrdinalIgnoreCase))
            {
                return new LaunchProjectResult
                {
                    Message = $"Failed to make '{targetProject.Name}' the startup project."
                };
            }

            dte.ExecuteCommand(noDebug ? "Debug.StartWithoutDebugging" : "Debug.Start");
            return new LaunchProjectResult { Started = true };
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return new LaunchProjectResult { Message = ex.Message };
        }
    }

    private static EnvDTE.Project? FindProjectByName(EnvDTE.Project project, string name)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        try
        {
            if (project.Kind == ProjectKinds.vsProjectKindSolutionFolder)
            {
                if (project.ProjectItems != null)
                {
                    foreach (ProjectItem item in project.ProjectItems)
                    {
                        if (item.SubProject != null)
                        {
                            var found = FindProjectByName(item.SubProject, name);
                            if (found != null)
                            {
                                return found;
                            }
                        }
                    }
                }

                return null;
            }

            return string.Equals(project.Name, name, StringComparison.OrdinalIgnoreCase)
                ? project
                : null;
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return null;
        }
    }

    /// <summary>
    /// Finds a project by display name first and by UniqueName second, so callers can pass the value
    /// that <see cref="GetStartupProjectAsync"/> returned as well as the name project_list shows.
    /// </summary>
    private static EnvDTE.Project? FindProject(EnvDTE.Solution? solution, string name)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        if (solution?.Projects == null)
        {
            return null;
        }

        foreach (EnvDTE.Project project in solution.Projects)
        {
            var match = FindProjectByName(project, name);
            if (match != null)
            {
                return match;
            }
        }

        foreach (EnvDTE.Project project in solution.Projects)
        {
            var match = FindProjectByUniqueName(project, name);
            if (match != null)
            {
                return match;
            }
        }

        return null;
    }

    private static EnvDTE.Project? FindProjectByUniqueName(EnvDTE.Project project, string uniqueName)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        try
        {
            if (project.Kind == ProjectKinds.vsProjectKindSolutionFolder)
            {
                if (project.ProjectItems != null)
                {
                    foreach (ProjectItem item in project.ProjectItems)
                    {
                        if (item.SubProject == null)
                        {
                            continue;
                        }

                        var found = FindProjectByUniqueName(item.SubProject, uniqueName);
                        if (found != null)
                        {
                            return found;
                        }
                    }
                }

                return null;
            }

            return string.Equals(project.UniqueName, uniqueName, StringComparison.OrdinalIgnoreCase)
                ? project
                : null;
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return null;
        }
    }

    public async Task<bool> DebugLaunchAsync()
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("DebugLaunch");

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        try
        {
            dte.ExecuteCommand("Debug.Start");
            return true;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public async Task<bool> DebugLaunchWithoutDebuggingAsync()
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("DebugLaunchWithoutDebugging");

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        try
        {
            dte.ExecuteCommand("Debug.StartWithoutDebugging");
            return true;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public async Task<bool> DebugContinueAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var debugger = (Debugger2)dte.Debugger;

        if (debugger.CurrentMode != dbgDebugMode.dbgBreakMode)
        {
            return false;
        }

        try
        {
            debugger.Go(false);
            return true;
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return false;
        }
    }

    public async Task<bool> DebugBreakAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var debugger = (Debugger2)dte.Debugger;

        if (debugger.CurrentMode != dbgDebugMode.dbgRunMode)
        {
            return false;
        }

        try
        {
            debugger.Break(false);
            return true;
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return false;
        }
    }

    public async Task<bool> DebugStopAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var debugger = (Debugger2)dte.Debugger;

        if (debugger.CurrentMode == dbgDebugMode.dbgDesignMode)
        {
            return false;
        }

        try
        {
            debugger.Stop(false);
            return true;
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return false;
        }
    }

    public async Task<bool> DebugStepOverAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var debugger = (Debugger2)dte.Debugger;

        if (debugger.CurrentMode != dbgDebugMode.dbgBreakMode)
        {
            return false;
        }

        try
        {
            debugger.StepOver(false);
            return true;
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return false;
        }
    }

    public async Task<bool> DebugStepIntoAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var debugger = (Debugger2)dte.Debugger;

        if (debugger.CurrentMode != dbgDebugMode.dbgBreakMode)
        {
            return false;
        }

        try
        {
            debugger.StepInto(false);
            return true;
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return false;
        }
    }

    public async Task<bool> DebugStepOutAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var debugger = (Debugger2)dte.Debugger;

        if (debugger.CurrentMode != dbgDebugMode.dbgBreakMode)
        {
            return false;
        }

        try
        {
            debugger.StepOut(false);
            return true;
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return false;
        }
    }

    public async Task<bool> DebugAddBreakpointAsync(
        string file,
        int line,
        string? condition = null,
        BreakpointConditionType conditionType = BreakpointConditionType.WhenTrue,
        int? hitCount = null,
        BreakpointHitCountType hitCountType = BreakpointHitCountType.None)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("DebugAddBreakpoint");

        if (!IsValidBreakpointConfiguration(line, hitCount, hitCountType))
        {
            activity?.SetStatus(ActivityStatusCode.Error, "Invalid breakpoint configuration");
            return false;
        }

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var debugger = (Debugger2)dte.Debugger;

        try
        {
            var normalizedPath = NormalizePath(file);
            debugger.Breakpoints.Add(
                Function: "",
                File: normalizedPath,
                Line: line,
                Condition: condition ?? string.Empty,
                ConditionType: ToDteConditionType(conditionType),
                HitCount: hitCount.GetValueOrDefault(),
                HitCountType: ToDteHitCountType(hitCountType));
            return true;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public async Task<bool> DebugSetBreakpointEnabledAsync(string file, int line, bool enabled)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("DebugSetBreakpointEnabled");

        if (line < 1)
        {
            activity?.SetStatus(ActivityStatusCode.Error, "Invalid breakpoint line");
            return false;
        }

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var debugger = (Debugger2)dte.Debugger;

        try
        {
            foreach (Breakpoint breakpoint in debugger.Breakpoints)
            {
                if (breakpoint.File != null && PathsEqual(breakpoint.File, file) && breakpoint.FileLine == line)
                {
                    breakpoint.Enabled = enabled;
                    return true;
                }
            }

            return false;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public async Task<bool> DebugRemoveBreakpointAsync(string file, int line)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("DebugRemoveBreakpoint");

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var debugger = (Debugger2)dte.Debugger;

        try
        {
            var breakpoints = debugger.Breakpoints;
            for (int i = breakpoints.Count; i >= 1; i--)
            {
                var bp = breakpoints.Item(i);
                if (bp.File != null && PathsEqual(bp.File, file) && bp.FileLine == line)
                {
                    bp.Delete();
                    return true;
                }
            }

            return false;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public async Task<List<BreakpointInfo>> DebugGetBreakpointsAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var debugger = (Debugger2)dte.Debugger;
        var results = new List<BreakpointInfo>();

        try
        {
            foreach (Breakpoint bp in debugger.Breakpoints)
            {
                try
                {
                    results.Add(new BreakpointInfo
                    {
                        File = bp.File ?? string.Empty,
                        Line = bp.FileLine,
                        Column = bp.FileColumn,
                        FunctionName = bp.FunctionName ?? string.Empty,
                        Condition = bp.Condition ?? string.Empty,
                        ConditionType = GetConditionTypeName(bp.ConditionType),
                        Enabled = bp.Enabled,
                        CurrentHits = bp.CurrentHits,
                        HitCountTarget = bp.HitCountTarget,
                        HitCountType = GetHitCountTypeName(bp.HitCountType)
                    });
                }
                catch (Exception ex)
                {
                    VsixTelemetry.TrackException(ex);
                }
            }
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
        }

        return results;
    }

    public async Task<List<LocalVariableInfo>> DebugGetLocalsAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var debugger = (Debugger2)dte.Debugger;
        var results = new List<LocalVariableInfo>();

        if (debugger.CurrentMode != dbgDebugMode.dbgBreakMode)
        {
            return results;
        }

        try
        {
            var frame = debugger.CurrentStackFrame;
            if (frame == null)
            {
                return results;
            }

            foreach (Expression local in frame.Locals)
            {
                try
                {
                    results.Add(new LocalVariableInfo
                    {
                        Name = local.Name,
                        Value = local.Value ?? string.Empty,
                        Type = local.Type ?? string.Empty,
                        IsValidValue = local.IsValidValue
                    });
                }
                catch (Exception ex)
                {
                    VsixTelemetry.TrackException(ex);
                }
            }
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
        }

        return results;
    }

    public async Task<ExpressionResult> DebugEvaluateExpressionAsync(string expression)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var debugger = (Debugger2)dte.Debugger;

        if (debugger.CurrentMode != dbgDebugMode.dbgBreakMode)
        {
            return new ExpressionResult
            {
                Expression = expression,
                IsValidValue = false,
                Value = "Debugger is not in Break mode"
            };
        }

        try
        {
            var expr = debugger.GetExpression(expression, false, 1000);
            return new ExpressionResult
            {
                Expression = expression,
                Value = expr.Value ?? string.Empty,
                Type = expr.Type ?? string.Empty,
                IsValidValue = expr.IsValidValue
            };
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return new ExpressionResult
            {
                Expression = expression,
                IsValidValue = false,
                Value = ex.Message
            };
        }
    }

    public async Task<bool> DebugSetVariableValueAsync(string variableName, string value)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("DebugSetVariableValue");

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var debugger = (Debugger2)dte.Debugger;

        if (debugger.CurrentMode != dbgDebugMode.dbgBreakMode)
        {
            return false;
        }

        try
        {
            var frame = debugger.CurrentStackFrame;
            if (frame == null)
            {
                return false;
            }

            foreach (Expression local in frame.Locals)
            {
                if (local.Name == variableName)
                {
                    local.Value = value;
                    return true;
                }
            }

            return false;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public async Task<List<CallStackFrameInfo>> DebugGetCallStackAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();
        var debugger = (Debugger2)dte.Debugger;
        var results = new List<CallStackFrameInfo>();

        if (debugger.CurrentMode != dbgDebugMode.dbgBreakMode)
        {
            return results;
        }

        try
        {
            var thread = debugger.CurrentThread;
            if (thread == null)
            {
                return results;
            }

            var depth = 0;
            foreach (EnvDTE.StackFrame frame in thread.StackFrames)
            {
                try
                {
                    var info = new CallStackFrameInfo
                    {
                        Depth = depth,
                        FunctionName = frame.FunctionName,
                        Module = frame.Module ?? string.Empty,
                        Language = frame.Language ?? string.Empty,
                        ReturnType = frame.ReturnType ?? string.Empty
                    };

                    if (frame is EnvDTE90a.StackFrame2 frame2)
                    {
                        info.FileName = frame2.FileName ?? string.Empty;
                        info.LineNumber = (int)frame2.LineNumber;
                    }

                    results.Add(info);
                    depth++;
                }
                catch (Exception ex)
                {
                    VsixTelemetry.TrackException(ex);
                }
            }
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
        }

        return results;
    }

    public async Task<ErrorListResult> GetErrorListAsync(ErrorListQuery query)
    {
        var result = new ErrorListResult();

        try
        {
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

            // Get the Error List service
            var errorListService = ServiceProvider.GetService(typeof(SVsErrorList));
            if (errorListService == null)
            {
                result.Items.Add(new ErrorItemInfo
                {
                    Description = "Error List service not available",
                    Severity = "Message"
                });
                return result;
            }

            // Cast to IErrorList to access the TableControl
            IErrorList? errorList = errorListService as IErrorList;
            if (errorList == null)
            {
                result.Items.Add(new ErrorItemInfo
                {
                    Description = "Could not access Error List",
                    Severity = "Message"
                });
                return result;
            }

            IWpfTableControl tableControl = errorList.TableControl;
            if (tableControl == null)
            {
                result.Items.Add(new ErrorItemInfo
                {
                    Description = "Could not access Error List table control",
                    Severity = "Message"
                });
                return result;
            }

            // Entries is only what the window displays, so anything its own filters hide is invisible here
            var notes = new List<string>();
            var hiddenEntries = ErrorListFilter.DescribeHiddenEntries(
                errorList.AreErrorsShown,
                errorList.AreWarningsShown,
                errorList.AreMessagesShown,
                errorList.AreBuildErrorSourceEntriesShown,
                errorList.AreOtherErrorSourceEntriesShown);
            if (hiddenEntries != null)
            {
                notes.Add(hiddenEntries);
            }

            var dte = await GetDteAsync();
            var filter = new ErrorListFilter(query, GetErrorListScopeContext(dte, query.Scope, notes));

            result = CollectErrorListEntries(
                tableControl.Entries,
                GetErrorListSeverity,
                CreateErrorListEntry,
                filter,
                query.MaxResults);
            result.Notes.AddRange(notes);
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            result.Items.Add(new ErrorItemInfo
            {
                Description = $"Error accessing Error List: {ex.Message}",
                Severity = "Message"
            });
        }

        return result;
    }

    /// <summary>
    /// Counts every Error List entry by severity, and collects up to <paramref name="maxResults"/>
    /// of the entries that match <paramref name="filter"/>.
    /// </summary>
    /// <remarks>
    /// The counts cover the whole Error List, not just the returned items, so the caller can tell
    /// how much was filtered out or cut off. Entries past the cap are counted but only read in full
    /// when a filter other than severity needs their details to decide whether they match.
    /// An entry whose severity cannot be read (<paramref name="getSeverity"/> returns null) is skipped,
    /// and one whose details cannot be read (<paramref name="createEntry"/> returns null) never matches.
    /// </remarks>
    internal static ErrorListResult CollectErrorListEntries<TEntry>(
        IEnumerable<TEntry> entries,
        Func<TEntry, string?> getSeverity,
        Func<TEntry, string, ErrorListEntry?> createEntry,
        ErrorListFilter filter,
        int maxResults)
    {
        var result = new ErrorListResult();
        var matchedCount = 0;

        foreach (var entry in entries)
        {
            var severity = getSeverity(entry);
            if (severity == null)
            {
                continue;
            }

            result.TotalCount++;
            if (severity == "Error") result.ErrorCount++;
            else if (severity == "Warning") result.WarningCount++;
            else result.MessageCount++;

            if (!filter.MatchesSeverity(severity))
            {
                continue;
            }

            if (matchedCount >= maxResults && !filter.NeedsEntryDetails)
            {
                matchedCount++;
                continue;
            }

            var errorListEntry = createEntry(entry, severity);
            if (errorListEntry == null || !filter.Matches(errorListEntry))
            {
                continue;
            }

            matchedCount++;
            if (matchedCount <= maxResults)
            {
                result.Items.Add(errorListEntry.Item);
            }
        }

        result.MatchedCount = matchedCount;
        result.Truncated = matchedCount > maxResults;
        return result;
    }

    private static string? GetErrorListSeverity(ITableEntryHandle entry)
    {
        try
        {
            if (entry.TryGetValue(StandardTableKeyNames.ErrorSeverity, out object severityObj) &&
                severityObj is __VSERRORCATEGORY errorCategory)
            {
                return errorCategory switch
                {
                    __VSERRORCATEGORY.EC_ERROR => "Error",
                    __VSERRORCATEGORY.EC_WARNING => "Warning",
                    _ => "Message"
                };
            }

            return "Message";
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return null;
        }
    }

    private static ErrorListEntry? CreateErrorListEntry(ITableEntryHandle entry, string severity)
    {
        try
        {
            var item = new ErrorItemInfo { Severity = severity };
            var projectNames = new List<string>();
            var projectGuids = new List<Guid>();

            if (entry.TryGetValue(StandardTableKeyNames.ErrorCode, out object codeObj))
            {
                item.ErrorCode = codeObj as string ?? "";
            }

            // An error in a shared file belongs to several projects, in which case ProjectName and
            // ProjectGuid are null and the plural keys carry them instead
            if (entry.TryGetValue(StandardTableKeyNames.ProjectName, out object projectObj) &&
                projectObj is string projectName &&
                projectName.Length > 0)
            {
                projectNames.Add(projectName);
            }

            if (entry.TryGetValue(StandardTableKeyNames.ProjectNames, out object projectNamesObj) &&
                projectNamesObj is IEnumerable<string> entryProjectNames)
            {
                foreach (var name in entryProjectNames)
                {
                    if (!string.IsNullOrEmpty(name) && !projectNames.Contains(name))
                    {
                        projectNames.Add(name);
                    }
                }
            }

            if (entry.TryGetValue(StandardTableKeyNames.ProjectGuid, out object projectGuidObj) &&
                projectGuidObj is Guid projectGuid &&
                projectGuid != Guid.Empty)
            {
                projectGuids.Add(projectGuid);
            }

            if (entry.TryGetValue(StandardTableKeyNames.ProjectGuids, out object projectGuidsObj) &&
                projectGuidsObj is IEnumerable<Guid> entryProjectGuids)
            {
                foreach (var guid in entryProjectGuids)
                {
                    if (guid != Guid.Empty && !projectGuids.Contains(guid))
                    {
                        projectGuids.Add(guid);
                    }
                }
            }

            item.Project = string.Join(", ", projectNames);

            if (entry.TryGetValue(StandardTableKeyNames.ErrorSource, out object sourceObj) &&
                sourceObj is ErrorSource errorSource)
            {
                item.Source = GetErrorSourceName(errorSource);
            }

            if (entry.TryGetValue(StandardTableKeyNames.BuildTool, out object toolObj))
            {
                item.Tool = toolObj as string ?? "";
            }

            if (entry.TryGetValue(StandardTableKeyNames.ErrorCategory, out object categoryObj))
            {
                item.Category = categoryObj as string ?? "";
            }

            if (entry.TryGetValue(StandardTableKeyNames.SuppressionState, out object suppressionObj) &&
                suppressionObj is SuppressionState suppressionState)
            {
                item.SuppressionState = GetSuppressionStateName(suppressionState);
            }

            if (entry.TryGetValue(StandardTableKeyNames.Text, out object textObj))
            {
                item.Description = textObj as string ?? "";
            }

            if (entry.TryGetValue(StandardTableKeyNames.DocumentName, out object docObj))
            {
                item.FilePath = docObj as string ?? "";
            }

            if (entry.TryGetValue(StandardTableKeyNames.Line, out object lineObj) && lineObj is int line)
            {
                item.Line = line;
            }

            if (entry.TryGetValue(StandardTableKeyNames.Column, out object colObj) && colObj is int column)
            {
                item.Column = column;
            }

            return new ErrorListEntry(item, projectNames, projectGuids);
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return null;
        }
    }

    internal static string GetErrorSourceName(ErrorSource source) =>
        source switch
        {
            ErrorSource.Build => ErrorListFilter.BuildSource,
            ErrorSource.Other => ErrorListFilter.IntelliSenseSource,
            _ => string.Empty
        };

    internal static string GetSuppressionStateName(SuppressionState state) =>
        state switch
        {
            SuppressionState.Active => nameof(ErrorListSuppressionState.Active),
            SuppressionState.Suppressed => nameof(ErrorListSuppressionState.Suppressed),
            SuppressionState.NotApplicable => nameof(ErrorListSuppressionState.NotApplicable),
            _ => string.Empty
        };

    private ErrorListScopeContext GetErrorListScopeContext(DTE2 dte, ErrorListScope scope, List<string> notes)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        var context = new ErrorListScopeContext();

        switch (scope)
        {
            case ErrorListScope.CurrentDocument:
            {
                context.ActiveDocumentPath = dte.ActiveDocument?.FullName;
                if (context.ActiveDocumentPath == null)
                {
                    notes.Add("No document is active, so the currentDocument scope matches nothing.");
                }

                break;
            }

            case ErrorListScope.OpenDocuments:
            {
                var paths = new List<string>();
                foreach (Document doc in dte.Documents)
                {
                    try
                    {
                        paths.Add(doc.FullName);
                    }
                    catch (Exception ex)
                    {
                        VsixTelemetry.TrackException(ex);
                    }
                }

                context.OpenDocumentPaths = paths;
                if (paths.Count == 0)
                {
                    notes.Add("No documents are open, so the openDocuments scope matches nothing.");
                }

                break;
            }

            case ErrorListScope.CurrentProject:
            {
                var activeDocument = dte.ActiveDocument;
                if (activeDocument == null)
                {
                    notes.Add("No document is active, so the currentProject scope matches nothing. It uses the project containing the active document.");
                    break;
                }

                var project = activeDocument.ProjectItem?.ContainingProject;
                if (project == null ||
                    string.Equals(project.Kind, EnvDTE.Constants.vsProjectKindMisc, StringComparison.OrdinalIgnoreCase))
                {
                    notes.Add("The active document does not belong to a project, so the currentProject scope matches nothing.");
                    break;
                }

                context.CurrentProjectName = project.Name;
                context.CurrentProjectGuid = GetProjectGuid(project);
                break;
            }
        }

        return context;
    }

    private Guid GetProjectGuid(EnvDTE.Project project)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        try
        {
            if (ServiceProvider.GetService(typeof(SVsSolution)) is IVsSolution solution &&
                ErrorHandler.Succeeded(solution.GetProjectOfUniqueName(project.UniqueName, out var hierarchy)) &&
                ErrorHandler.Succeeded(solution.GetGuidOfProject(hierarchy, out var projectGuid)))
            {
                return projectGuid;
            }
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
        }

        // Matching falls back to the project name
        return Guid.Empty;
    }

    public async Task<List<OutputPaneInfo>> GetOutputPanesAsync()
    {
        var panes = new List<OutputPaneInfo>();

        try
        {
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

            var dte = await GetDteAsync();

            if (dte.ToolWindows?.OutputWindow?.OutputWindowPanes != null)
            {
                // Enumerate all actual panes in the Output window
                foreach (EnvDTE.OutputWindowPane pane in dte.ToolWindows.OutputWindow.OutputWindowPanes)
                {
                    panes.Add(new OutputPaneInfo
                    {
                        Name = pane.Name,
                        Guid = pane.Guid ?? string.Empty  // Custom panes may not have a GUID
                    });
                }
            }
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
        }

        return panes;
    }

    public async Task<OutputReadResult> ReadOutputPaneAsync(string paneIdentifier)
    {
        var result = new OutputReadResult { PaneName = paneIdentifier };

        try
        {
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

            var dte = await GetDteAsync();

            if (dte.ToolWindows?.OutputWindow == null)
            {
                result.Content = "Output window not available";
                return result;
            }

            // Find the matching pane by name (works for both well-known and custom panes)
            EnvDTE.OutputWindowPane? targetPane = null;

            foreach (EnvDTE.OutputWindowPane outputPane in dte.ToolWindows.OutputWindow.OutputWindowPanes)
            {
                if (outputPane.Name == paneIdentifier)
                {
                    targetPane = outputPane;
                    break;
                }
            }

            if (targetPane == null)
            {
                result.Content = $"Output pane '{paneIdentifier}' not found";
                return result;
            }

            // Read the text using the documented approach:
            // 1) Get the TextDocument
            // 2) Get StartPoint and create EditPoint
            // 3) Call GetText with EndPoint
            try
            {
                // Check if TextDocument is available
                if (targetPane.TextDocument == null)
                {
                    result.Content = $"Output pane '{paneIdentifier}' is empty or not yet initialized. " +
                        "Trigger an action for this pane (e.g., start debugging, build, or write to it).";
                    return result;
                }

                try
                {
                    EnvDTE.TextDocument textDoc = targetPane.TextDocument;
                    EnvDTE.EditPoint startPoint = textDoc.StartPoint.CreateEditPoint();
                    EnvDTE.TextPoint endPoint = textDoc.EndPoint;

                    string text = startPoint.GetText(endPoint);
                    result.Content = text;
                    return result;
                }
                catch (System.Runtime.InteropServices.COMException comEx) when (comEx.HResult == unchecked((int)0x80004005))
                {
                    // E_FAIL: TextDocument exists but is not accessible (pane not initialized)
                    result.Content = $"Output pane '{paneIdentifier}' is not yet initialized. " +
                        "Trigger an action for this pane to generate content.";
                    return result;
                }
            }
            catch (Exception innerEx)
            {
                result.Content = $"Could not read TextDocument: {innerEx.Message}";
                return result;
            }
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            result.Content = $"Error reading output pane: {ex.Message}";
        }

        return result;
    }

    public async Task<bool> WriteOutputPaneAsync(string paneIdentifier, string message, bool activate = false)
    {
        try
        {
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

            var outputWindow = ServiceProvider.GetService(typeof(SVsOutputWindow)) as IVsOutputWindow;
            if (outputWindow == null)
            {
                return false;
            }

            // Parse identifier as GUID or name
            Guid paneGuid = Guid.Empty;
            bool isCustomPane = false;

            if (Guid.TryParse(paneIdentifier, out var parsedGuid))
            {
                paneGuid = parsedGuid;
                isCustomPane = !IsWellKnownPane(paneGuid);
            }
            else
            {
                // Map well-known names to GUIDs
                paneGuid = paneIdentifier.ToLowerInvariant() switch
                {
                    "build" => VSConstants.OutputWindowPaneGuid.BuildOutputPane_guid,
                    "debug" => VSConstants.OutputWindowPaneGuid.DebugPane_guid,
                    "general" => VSConstants.OutputWindowPaneGuid.GeneralPane_guid,
                    _ => Guid.NewGuid()  // Create custom pane with new GUID
                };

                isCustomPane = paneIdentifier.ToLowerInvariant() switch
                {
                    "build" or "debug" or "general" => false,
                    _ => true
                };
            }

            // Try to get existing pane
            var paneGuidRef = paneGuid;
            int hr = outputWindow.GetPane(ref paneGuidRef, out IVsOutputWindowPane? pane);

            // If pane doesn't exist and it's a custom pane, create it
            if (hr != 0 && isCustomPane)
            {
                hr = outputWindow.CreatePane(ref paneGuid, paneIdentifier, 1, 1);
                if (hr != 0)
                {
                    return false;
                }

                // Get the newly created pane
                paneGuidRef = paneGuid;
                hr = outputWindow.GetPane(ref paneGuidRef, out pane);
                if (hr != 0 || pane == null)
                {
                    return false;
                }
            }
            else if (hr != 0 || pane == null)
            {
                // System pane not found - don't create
                return false;
            }

            // Write message to pane
            pane.OutputStringThreadSafe(message + "\r\n");

            // Activate pane if requested
            if (activate)
            {
                pane.Activate();
            }

            return true;
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return false;
        }
    }

    private IVsOutputWindowPane? GetPaneByIdentifier(IVsOutputWindow outputWindow, string paneIdentifier)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        if (Guid.TryParse(paneIdentifier, out var paneGuid))
        {
            var guidRef = paneGuid;
            outputWindow.GetPane(ref guidRef, out var pane);
            return pane;
        }

        // Map well-known names
        var guid = paneIdentifier.ToLowerInvariant() switch
        {
            "build" => VSConstants.OutputWindowPaneGuid.BuildOutputPane_guid,
            "debug" => VSConstants.OutputWindowPaneGuid.DebugPane_guid,
            "general" => VSConstants.OutputWindowPaneGuid.GeneralPane_guid,
            _ => Guid.Empty
        };

        if (guid != Guid.Empty)
        {
            var guidRef = guid;
            outputWindow.GetPane(ref guidRef, out var pane);
            return pane;
        }

        return null;
    }

    private bool IsWellKnownPane(Guid paneGuid)
    {
        return paneGuid == VSConstants.OutputWindowPaneGuid.BuildOutputPane_guid ||
               paneGuid == VSConstants.OutputWindowPaneGuid.DebugPane_guid ||
               paneGuid == VSConstants.OutputWindowPaneGuid.GeneralPane_guid;
    }

    private static readonly Dictionary<string, string> ToolWindowCommands = new(StringComparer.OrdinalIgnoreCase)
    {
        ["SolutionExplorer"] = "View.SolutionExplorer",
        ["ErrorList"] = "View.ErrorList",
        ["Output"] = "View.Output",
        ["TeamExplorer"] = "View.TeamExplorer",
        ["Terminal"] = "View.Terminal",
        ["TaskList"] = "View.TaskList",
        ["Properties"] = "View.PropertiesWindow",
        ["Toolbox"] = "View.Toolbox",
        ["FindResults"] = "View.FindResults1",
        ["Bookmarks"] = "View.BookmarkWindow",
    };

    public async Task<List<Shared.Models.WindowInfo>> GetWindowsAsync()
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("GetWindows");
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        try
        {
            var windows = new List<Shared.Models.WindowInfo>();

            foreach (Window window in dte.Windows)
            {
                try
                {
                    windows.Add(new Shared.Models.WindowInfo
                    {
                        Caption = window.Caption,
                        Kind = window.Document != null ? "Document" : "Tool",
                        IsVisible = window.Visible,
                        ObjectKind = window.ObjectKind ?? string.Empty,
                    });
                }
                catch (Exception)
                {
                    // Some windows may not be accessible
                }
            }

            return windows;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return new List<Shared.Models.WindowInfo>();
        }
    }

    public async Task<bool> ActivateWindowAsync(string caption)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("ActivateWindow");
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        try
        {
            foreach (Window window in dte.Windows)
            {
                try
                {
                    if (string.Equals(window.Caption, caption, StringComparison.OrdinalIgnoreCase))
                    {
                        window.Activate();
                        return true;
                    }
                }
                catch (Exception)
                {
                    // Some windows may not be accessible
                }
            }

            return false;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public async Task<bool> ShowToolWindowAsync(string name)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("ShowToolWindow");
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        try
        {
            if (!ToolWindowCommands.TryGetValue(name, out var command))
            {
                return false;
            }

            dte.ExecuteCommand(command);
            return true;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public async Task<bool> HideToolWindowAsync(string caption)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("HideToolWindow");
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        try
        {
            foreach (Window window in dte.Windows)
            {
                try
                {
                    if (string.Equals(window.Caption, caption, StringComparison.OrdinalIgnoreCase))
                    {
                        window.Close();
                        return true;
                    }
                }
                catch (Exception)
                {
                    // Some windows may not be accessible
                }
            }

            return false;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public static IReadOnlyCollection<string> GetSupportedToolWindowNames()
    {
        return ToolWindowCommands.Keys;
    }

    /// <summary>
    /// Test Explorer exposes no documented cancel command, so the first candidate that the
    /// running Visual Studio actually recognises is used.
    /// </summary>
    private static readonly string[] CancelTestRunCommands =
    {
        "TestExplorer.CancelTestRun",
        "TestExplorer.CancelTests"
    };

    /// <summary>
    /// Commands that create and activate the Test Explorer tool window. The first one the
    /// running Visual Studio recognises is used; <c>View.TestExplorer</c> is canonical but some
    /// builds also expose <c>TestExplorer.ShowTestExplorer</c>.
    /// </summary>
    private static readonly string[] ShowTestExplorerCommands =
    {
        "View.TestExplorer",
        "TestExplorer.ShowTestExplorer"
    };

    private TestExplorerInterop? _testExplorer;

    private TestExplorerInterop TestExplorer =>
        _testExplorer ??= new TestExplorerInterop(
            () => ServiceProvider.GetService(typeof(SComponentModel)) as IComponentModel);

    /// <summary>
    /// Test Explorer's MEF services are registered at startup but stay not-running until its tool
    /// window is created, so a fresh Visual Studio launch reports "not initialized" until someone
    /// opens Test Explorer. Run/debug tools create the window proactively — the same action as
    /// View → Test Explorer — and wait briefly for the service to start, instead of requiring a
    /// manual foreground click. Safe to call repeatedly: once the service is running this is a
    /// fast no-op.
    /// </summary>
    private async Task EnsureTestExplorerInitializedAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

        if (TestExplorer.IsTestServiceRunning())
        {
            return;
        }

        using var activity = VsixTelemetry.Tracer.StartActivity("EnsureTestExplorerInitialized");
        var dte = await GetDteAsync();

        foreach (var command in ShowTestExplorerCommands)
        {
            try
            {
                dte.ExecuteCommand(command);
                break;
            }
            catch (Exception ex)
            {
                // The command may be disabled or named differently on this Visual Studio build;
                // try the next candidate and let the poll below catch a window already opening.
                VsixTelemetry.TrackException(ex);
            }
        }

        // The service flips to running once the TestWindow host starts; discovery then continues
        // in the background. Give it a bounded moment to come up before giving up.
        for (var attempt = 0; attempt < 20; attempt++)
        {
            if (TestExplorer.IsTestServiceRunning())
            {
                return;
            }

            await Task.Delay(500);
        }

        activity?.SetStatus(ActivityStatusCode.Error, "Test Explorer did not become ready in time.");
    }

    public async Task<bool> RunAllTestsAsync()
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("RunAllTests");
        await EnsureTestExplorerInitializedAsync();
        return await StartTestRunAsync("TestExplorer.RunAllTests", activity);
    }

    public async Task<bool> DebugAllTestsAsync()
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("DebugAllTests");
        await EnsureTestExplorerInitializedAsync();
        return await StartTestRunAsync("TestExplorer.DebugAllTests", activity);
    }

    private async Task<bool> StartTestRunAsync(string command, Activity? activity)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        // Subscribe before issuing the command, otherwise the run's own state changes are
        // missed and test_status reports NoRunObserved for a run that is already going.
        TestExplorer.EnsureTracking();

        try
        {
            if (!IsCommandAvailable(dte, command))
            {
                return false;
            }

            dte.ExecuteCommand(command);
            return true;
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return false;
        }
    }

    public async Task<TestTargetResult> RunTestsInContextAsync(string target, bool debug)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity(
            debug ? "DebugTestsInContext" : "RunTestsInContext");

        if (string.IsNullOrWhiteSpace(target))
        {
            return new TestTargetResult { Message = "A class or method name is required." };
        }

        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        await EnsureTestExplorerInitializedAsync();
        try
        {
            var testList = await TestExplorer.GetTestsAsync(target.Trim(), null, 1000);
            if (!testList.Available)
            {
                return new TestTargetResult
                {
                    Message = testList.Message ?? "Test Explorer test discovery is unavailable."
                };
            }

            var matches = TestExplorerInterop.FindTestsForTarget(testList.Tests, target.Trim());
            if (matches.Count == 0)
            {
                return new TestTargetResult
                {
                    Message = $"No discovered Test Explorer tests match '{target}'. Use test_list to inspect discovered test IDs."
                };
            }

            var isClassTarget = matches.All(test =>
                test.FullyQualifiedName.StartsWith(target.Trim() + ".", StringComparison.OrdinalIgnoreCase)
                || test.FullyQualifiedName.IndexOf("." + target.Trim() + ".", StringComparison.OrdinalIgnoreCase) >= 0);
            if (matches.Count > 1 && !isClassTarget)
            {
                return new TestTargetResult
                {
                    Message = $"'{target}' matches multiple tests. Use test_list and run the selected test IDs, or provide a fully qualified name."
                };
            }

            TestExplorer.EnsureTracking();
            var operation = await TestExplorer.RunTestsAsync(
                matches.Select(test => test.Id).ToList(),
                debug);
            var selected = matches[0];

            return new TestTargetResult
            {
                Started = operation.Started,
                ResolvedTarget = matches.Count == 1 ? selected.FullyQualifiedName : target.Trim(),
                FilePath = selected.FilePath,
                Line = selected.LineNumber,
                Message = operation.Message
            };
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return new TestTargetResult { Message = ex.Message };
        }
    }

    public async Task<TestExplorerTestListResult> GetTestExplorerTestsAsync(
        string? filter,
        string? state,
        int maxResults)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        return await TestExplorer.GetTestsAsync(filter, state, maxResults);
    }

    public async Task<TestExplorerTestResultsResult> GetTestExplorerResultsAsync(
        IReadOnlyCollection<string>? testIds,
        string? filter,
        bool failedOnly,
        int maxResults)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        return await TestExplorer.GetResultsAsync(testIds, filter, failedOnly, maxResults);
    }

    public async Task<TestExplorerSelectionResult> RunSelectedTestsAsync(
        IReadOnlyCollection<string> testIds,
        bool debug)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        await EnsureTestExplorerInitializedAsync();
        TestExplorer.EnsureTracking();
        return await TestExplorer.RunTestsAsync(testIds, debug);
    }

    public async Task<bool> CancelTestRunAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        foreach (var command in CancelTestRunCommands)
        {
            try
            {
                if (!IsCommandAvailable(dte, command))
                {
                    continue;
                }

                dte.ExecuteCommand(command);
                return true;
            }
            catch (Exception ex)
            {
                VsixTelemetry.TrackException(ex);
            }
        }

        return false;
    }

    public async Task<TestRunStatus> GetTestRunStatusAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        return await TestExplorer.GetRunStatusAsync();
    }

    public async Task<TestStats> GetTestStatsAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        return TestExplorer.GetStats();
    }

    private TestResultsInterop? _testResults;

    private TestResultsInterop TestResults =>
        _testResults ??= new TestResultsInterop(
            () => ServiceProvider.GetService(typeof(SComponentModel)) as IComponentModel);

    public async Task<TestResultsReport> GetTestResultsAsync(TestResultsQuery query)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("GetTestResults");
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

        var report = await TestResults.GetResultsAsync(query);
        report.State = (await TestExplorer.GetRunStatusAsync()).State;

        return report;
    }

    private const string AnalyzeCoverageCommand = "Test.AnalyzeCodeCoverageForAllTests";
    private const string CoverageResultsCommand = "Test.CodeCoverageResults";

    private const string CoverageUnsupportedMessage =
        "This edition of Visual Studio has no code coverage support. Code coverage was limited to "
        + "Enterprise through VS 2022; it is available in all editions from VS 2026.";

    private CoverageInterop? _coverage;

    private CoverageInterop Coverage => _coverage ??= new CoverageInterop();

    public async Task<CoverageRunResult> AnalyzeCodeCoverageAsync()
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("AnalyzeCodeCoverage");
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        try
        {
            // An unknown command means the edition lacks coverage entirely; a known but disabled
            // one means it is momentarily unavailable. Those need different advice.
            var command = TryGetCommand(dte, AnalyzeCoverageCommand);
            if (command == null)
            {
                return new CoverageRunResult { Message = CoverageUnsupportedMessage };
            }

            if (!command.IsAvailable)
            {
                return new CoverageRunResult
                {
                    Supported = true,
                    Message = "Code coverage is not available right now. A build or test run may be "
                        + "in progress, or the solution may have no discovered tests."
                };
            }

            // Coverage runs the tests, so this returns as soon as the run is queued. Poll
            // test_status for completion before reading results.
            dte.ExecuteCommand(AnalyzeCoverageCommand);

            return new CoverageRunResult { Started = true, Supported = true };
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return new CoverageRunResult { Supported = true, Message = ex.Message };
        }
    }

    public async Task<bool> ShowCoverageResultsAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
        var dte = await GetDteAsync();

        try
        {
            if (!IsCommandAvailable(dte, CoverageResultsCommand))
            {
                return false;
            }

            dte.ExecuteCommand(CoverageResultsCommand);
            return true;
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return false;
        }
    }

    public async Task<CoverageReportResult> GetCoverageReportAsync(
        string? coverageFile,
        string? detail,
        string? filter)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("GetCoverageReport");
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

        var resolved = string.IsNullOrWhiteSpace(coverageFile)
            ? CoverageInterop.FindNewestCoverageFile(GetTestResultsDirectory())
            : NormalizePath(coverageFile!);

        if (resolved == null)
        {
            return new CoverageReportResult
            {
                Message = "No .coverage file was found under the solution's TestResults folder. "
                    + "Run coverage_analyze first, or pass an explicit coverageFile path."
            };
        }

        return Coverage.ReadReport(resolved, ParseDetail(detail), filter);
    }

    private static CoverageDetail ParseDetail(string? detail) => detail?.ToLowerInvariant() switch
    {
        "method" => CoverageDetail.Method,
        "summary" => CoverageDetail.Summary,
        _ => CoverageDetail.Class
    };

    private string? GetTestResultsDirectory()
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        try
        {
            var dte = ServiceProvider.GetService(typeof(DTE)) as DTE2;
            var solutionFile = dte?.Solution?.FullName;
            if (string.IsNullOrEmpty(solutionFile))
            {
                return null;
            }

            var solutionDirectory = Path.GetDirectoryName(solutionFile);
            return solutionDirectory == null
                ? null
                : Path.Combine(solutionDirectory, "TestResults");
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return null;
        }
    }

    /// <summary>
    /// Returns the command when Visual Studio knows about it, or null when it does not exist in
    /// this installation. Commands.Item throws for unknown names.
    /// </summary>
    private static Command? TryGetCommand(DTE2 dte, string name)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        try
        {
            return dte.Commands.Item(name);
        }
        catch (Exception)
        {
            return null;
        }
    }

    private TerminalInterop? _terminal;

    private TerminalInterop Terminal => _terminal ??= new TerminalInterop(GetServiceBroker, GetVsService);

    private object? GetVsService(Type serviceType)
    {
        ThreadHelper.ThrowIfNotOnUIThread();
        return ServiceProvider.GetService(serviceType);
    }

    private IServiceBroker? GetServiceBroker()
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        var container = ServiceProvider.GetService(typeof(SVsBrokeredServiceContainer))
            as IBrokeredServiceContainer;

        return container?.GetFullAccessServiceBroker();
    }

    public void Dispose() => _terminal?.Dispose();

    public async Task<TerminalResult> CreateTerminalAsync(
        string? name,
        string? workingDirectory,
        bool activate = true)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("CreateTerminal");
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

        try
        {
            var resolvedDirectory = ResolveTerminalWorkingDirectory(workingDirectory);

            var outcome = await Terminal.CreateTerminalAsync(
                name,
                resolvedDirectory,
                CancellationToken.None,
                activate);

            return ToTerminalResult(outcome, command: null, resolvedDirectory);
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return new TerminalResult { Message = ex.Message };
        }
    }

    public async Task<TerminalResult> RunInTerminalAsync(
        string? terminalId,
        string? name,
        string? workingDirectory,
        string command,
        int waitMilliseconds,
        bool activate = true)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("RunInTerminal");
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

        try
        {
            // A reused terminal keeps its current directory unless the caller asks for a
            // specific one, so only resolve the solution-directory fallback for new terminals.
            var directory = string.IsNullOrWhiteSpace(terminalId)
                ? ResolveTerminalWorkingDirectory(workingDirectory)
                : string.IsNullOrWhiteSpace(workingDirectory) ? null : NormalizePath(workingDirectory!);

            var outcome = await Terminal.RunInTerminalAsync(
                terminalId,
                name,
                directory,
                command,
                CancellationToken.None,
                waitMilliseconds,
                activate);

            return ToTerminalResult(outcome, command, directory);
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return new TerminalResult { Message = ex.Message };
        }
    }

    private static TerminalResult ToTerminalResult(
        TerminalCreateOutcome outcome,
        string? command,
        string? workingDirectory) =>
        new()
        {
            Created = outcome.Created,
            Reused = outcome.Reused,
            TerminalId = outcome.Created || outcome.Reused ? outcome.TerminalId.ToString() : null,
            Command = command,
            WorkingDirectory = workingDirectory,
            DeveloperEnvironment = outcome.DeveloperEnvironment,
            Output = outcome.Output,
            Message = outcome.Message
        };

    /// <summary>
    /// Falls back to the open solution's directory so that a caller who omits the working
    /// directory lands somewhere useful rather than in the Visual Studio install directory,
    /// which is where devenv's own current directory usually points.
    /// </summary>
    private string? ResolveTerminalWorkingDirectory(string? workingDirectory)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        if (!string.IsNullOrWhiteSpace(workingDirectory))
        {
            return NormalizePath(workingDirectory!);
        }

        try
        {
            var dte = ServiceProvider.GetService(typeof(DTE)) as DTE2;
            var solutionFile = dte?.Solution?.FullName;

            return string.IsNullOrEmpty(solutionFile)
                ? null
                : Path.GetDirectoryName(solutionFile);
        }
        catch (Exception ex)
        {
            VsixTelemetry.TrackException(ex);
            return null;
        }
    }

    public async Task<TerminalListResult> GetTerminalsAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

        var ids = await Terminal.GetTerminalIdsAsync(CancellationToken.None);
        if (ids == null)
        {
            return new TerminalListResult { Message = TerminalInterop.UnavailableMessage };
        }

        return new TerminalListResult
        {
            Available = true,
            TerminalIds = ids.Select(id => id.ToString()).ToList()
        };
    }

    public async Task<bool> ShowTerminalAsync(string terminalId)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

        return Guid.TryParse(terminalId, out var id)
            && await Terminal.ShowTerminalAsync(id, CancellationToken.None);
    }

    public async Task<bool> CloseTerminalAsync(string terminalId)
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

        return Guid.TryParse(terminalId, out var id)
            && await Terminal.CloseTerminalAsync(id, CancellationToken.None);
    }

    public async Task<bool> CloseAllTerminalsAsync()
    {
        await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

        return await Terminal.CloseAllTerminalsAsync(CancellationToken.None);
    }

    private DialogAutomation? _dialogs;

    private DialogAutomation Dialogs => _dialogs ??= new DialogAutomation();

    /// <remarks>
    /// Never switches to the UI thread. A modal dialog is what holds that thread, so this has to
    /// answer while the call that raised the dialog is still waiting on it.
    /// </remarks>
    public async Task<DialogListResult> GetDialogsAsync()
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("GetDialogs");

        try
        {
            return await Dialogs.GetDialogsAsync().ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return new DialogListResult { Message = $"Could not enumerate dialogs: {ex.Message}" };
        }
    }

    /// <remarks>
    /// Never switches to the UI thread, for the same reason as <see cref="GetDialogsAsync"/>.
    /// </remarks>
    public async Task<DialogResponseResult> RespondToDialogAsync(string button, string? dialogId)
    {
        using var activity = VsixTelemetry.Tracer.StartActivity("RespondToDialog");

        try
        {
            return await Dialogs.RespondAsync(button, dialogId).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Message);
            activity?.RecordException(ex);
            return new DialogResponseResult { Button = button, DialogId = dialogId, Message = ex.Message };
        }
    }

    /// <remarks>
    /// Called after every tool call to decide whether its output needs a warning, so unlike the
    /// methods above this stays a bare Win32 enumeration: no telemetry activity, no UI Automation
    /// and never the UI thread.
    /// </remarks>
    public Task<bool> HasBlockingDialogsAsync() => Task.FromResult(Dialogs.HasBlockingDialogs());

    /// <summary>
    /// ExecuteCommand throws when a command is disabled or unknown, which for Test Explorer is
    /// the normal state before discovery finishes. Probing first keeps that an ordinary result
    /// instead of an exception.
    /// </summary>
    private static bool IsCommandAvailable(DTE2 dte, string command)
    {
        ThreadHelper.ThrowIfNotOnUIThread();

        try
        {
            return dte.Commands.Item(command)?.IsAvailable == true;
        }
        catch (Exception)
        {
            return false;
        }
    }
}
