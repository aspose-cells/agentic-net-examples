// Title: Export worksheet protection settings to a JSON file with Aspose.Cells for .NET (C#)
// Common Searches: how to extract Excel worksheet protection flags to JSON using Aspose.Cells in C# | C# code to audit sheet protection settings with Aspose.Cells and save as JSON | Aspose.Cells export worksheet security configuration to a JSON report | retrieve worksheet protection properties and serialize to JSON in .NET | generate JSON file of Excel sheet protection details using Aspose.Cells
// Tags: Aspose.Cells worksheet protection export to JSON | C# serialize Excel sheet protection settings | extract worksheet protection flags .NET | audit Excel worksheet security Aspose.Cells | JSON report of worksheet protection properties

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace WorksheetProtectionExport
{
    // Simple POCO to hold protection settings for a worksheet
    // The sample loads an Excel workbook with Aspose.Cells, iterates each worksheet, captures its protection status and all allowed actions into a POCO, serializes the collection to a pretty‑printed JSON file, and writes the report to the same folder as the source workbook.
    public class WorksheetProtectionInfo
    {
        public string WorksheetName { get; set; } = string.Empty;
        public bool IsProtected { get; set; }
        public bool IsProtectedWithPassword { get; set; }
        public string Password { get; set; } = string.Empty;

        public bool AllowDeletingColumn { get; set; }
        public bool AllowDeletingRow { get; set; }
        public bool AllowEditingContent { get; set; }
        public bool AllowEditingObject { get; set; }
        public bool AllowEditingScenario { get; set; }
        public bool AllowFiltering { get; set; }
        public bool AllowFormattingCell { get; set; }
        public bool AllowFormattingColumn { get; set; }
        public bool AllowFormattingRow { get; set; }
        public bool AllowInsertingColumn { get; set; }
        public bool AllowInsertingHyperlink { get; set; }
        public bool AllowInsertingRow { get; set; }
        public bool AllowSelectingLockedCell { get; set; }
        public bool AllowSelectingUnlockedCell { get; set; }
        public bool AllowSorting { get; set; }
        public bool AllowUsingPivotTable { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine the input Excel file path
                string excelPath;
                if (args.Length > 0 && File.Exists(args[0]))
                {
                    excelPath = args[0];
                }
                else
                {
                    Console.Write("Enter the full path to the Excel file to audit: ");
                    excelPath = Console.ReadLine() ?? string.Empty;
                    if (string.IsNullOrWhiteSpace(excelPath) || !File.Exists(excelPath))
                    {
                        Console.Error.WriteLine("The specified file does not exist. Exiting.");
                        return;
                    }
                }

                // Load the workbook safely
                Workbook workbook;
                try
                {
                    workbook = new Workbook(excelPath);
                }
                catch (Exception loadEx)
                {
                    Console.Error.WriteLine($"Failed to load workbook: {loadEx.Message}");
                    return;
                }

                using (workbook)
                {
                    var protectionInfos = new List<WorksheetProtectionInfo>();

                    // Iterate through each worksheet
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        Protection protection = sheet.Protection;

                        var info = new WorksheetProtectionInfo
                        {
                            WorksheetName = sheet.Name,
                            // Worksheet.IsProtected indicates whether the sheet is protected
                            IsProtected = sheet.IsProtected,
                            IsProtectedWithPassword = protection.IsProtectedWithPassword,
                            Password = protection.Password ?? string.Empty,

                            AllowDeletingColumn = protection.AllowDeletingColumn,
                            AllowDeletingRow = protection.AllowDeletingRow,
                            AllowEditingContent = protection.AllowEditingContent,
                            AllowEditingObject = protection.AllowEditingObject,
                            AllowEditingScenario = protection.AllowEditingScenario,
                            AllowFiltering = protection.AllowFiltering,
                            AllowFormattingCell = protection.AllowFormattingCell,
                            AllowFormattingColumn = protection.AllowFormattingColumn,
                            AllowFormattingRow = protection.AllowFormattingRow,
                            AllowInsertingColumn = protection.AllowInsertingColumn,
                            AllowInsertingHyperlink = protection.AllowInsertingHyperlink,
                            AllowInsertingRow = protection.AllowInsertingRow,
                            AllowSelectingLockedCell = protection.AllowSelectingLockedCell,
                            AllowSelectingUnlockedCell = protection.AllowSelectingUnlockedCell,
                            AllowSorting = protection.AllowSorting,
                            AllowUsingPivotTable = protection.AllowUsingPivotTable
                        };

                        protectionInfos.Add(info);
                    }

                    // Serialize to JSON (pretty printed)
                    var jsonOptions = new JsonSerializerOptions { WriteIndented = true };
                    string json = JsonSerializer.Serialize(protectionInfos, jsonOptions);

                    // Determine output path (same folder as input file)
                    string outputPath = Path.Combine(
                        Path.GetDirectoryName(excelPath) ?? Environment.CurrentDirectory,
                        "WorksheetProtectionSettings.json");

                    // Write JSON to file
                    File.WriteAllText(outputPath, json);
                    Console.WriteLine($"Protection settings exported successfully to: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.Error.WriteLine("An error occurred while exporting protection settings:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
