using System;
using System.Collections.Generic;

namespace BvpNot.Core
{
    public enum RegisterKind { Bvp, Not }

    public sealed class Diagnostic
    {
        public Diagnostic(string file, string sheet, int? row, string cell, string originalValue,
            string person, string material, string department, string message)
        {
            File = file;
            Sheet = sheet;
            Row = row;
            Cell = cell;
            OriginalValue = originalValue;
            Person = person;
            Material = material;
            Department = department;
            Message = message;
        }

        public string File { get; }
        public string Sheet { get; }
        public int? Row { get; }
        public string Cell { get; }
        public string OriginalValue { get; }
        public string Person { get; }
        public string Material { get; }
        public string Department { get; }
        public string Message { get; }
    }

    public sealed class MergeResult
    {
        public MergeResult(string workbookPath, string protocolPath, int filesFound, int filesRead,
            int sourceRows, int outputRows, IReadOnlyList<Diagnostic> diagnostics, bool isComplete,
            string snapshotPath)
        {
            WorkbookPath = workbookPath;
            ProtocolPath = protocolPath;
            FilesFound = filesFound;
            FilesRead = filesRead;
            SourceRows = sourceRows;
            OutputRows = outputRows;
            Diagnostics = diagnostics ?? throw new ArgumentNullException(nameof(diagnostics));
            IsComplete = isComplete;
            SnapshotPath = snapshotPath;
        }

        public string WorkbookPath { get; }
        public string ProtocolPath { get; }
        public int FilesFound { get; }
        public int FilesRead { get; }
        public int SourceRows { get; }
        public int OutputRows { get; }
        public bool IsComplete { get; }
        /// <summary>Путь к своду неполного прогона: найденные записи сохранены, но база не подтверждена.</summary>
        public string SnapshotPath { get; }
        public IReadOnlyList<Diagnostic> Diagnostics { get; }
    }

    public interface IMergeService
    {
        MergeResult Merge(RegisterKind kind, string inputFolder, string outputFolder);
    }

    public interface ITemplateMergeService : IMergeService
    {
        MergeResult Merge(RegisterKind kind, string inputFolder, string outputFolder, string templatePath, string previousPath);

        MergeResult Merge(RegisterKind kind, string inputFolder, string outputFolder, string templatePath,
            string previousPath, Action<string> progress);
    }
}
