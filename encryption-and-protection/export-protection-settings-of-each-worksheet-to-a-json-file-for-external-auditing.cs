using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace WorksheetProtectionExport
{
    // Model representing the protection settings of a worksheet
    public class WorksheetProtectionInfo
    {
        public string WorksheetName { get; set; } = string.Empty;
        public bool IsProtected { get; set; }
        public bool AllowDeletingColumn { get; set; }
        public bool AllowDeletingRow { get; set; }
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
            // Paths for input Excel and output JSON
            string excelPath = "input.xlsx";
            string jsonPath = "worksheet_protection.json";

            try
            {
                // Verify that the input file exists
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Error: The file '{excelPath}' was not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(excelPath);

                // Collect protection info for each worksheet
                List<WorksheetProtectionInfo> protectionInfos = new List<WorksheetProtectionInfo>();

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Access the protection object of the worksheet
                    var protection = sheet.Protection;

                    WorksheetProtectionInfo info = new WorksheetProtectionInfo
                    {
                        WorksheetName = sheet.Name,
                        // Use Worksheet.IsProtected (available in Aspose.Cells) instead of Protection.IsProtected
                        IsProtected = sheet.IsProtected,
                        AllowDeletingColumn = protection.AllowDeletingColumn,
                        AllowDeletingRow = protection.AllowDeletingRow,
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

                // Serialize to JSON with indentation
                JsonSerializerOptions options = new JsonSerializerOptions { WriteIndented = true };
                string json = JsonSerializer.Serialize(protectionInfos, options);

                // Ensure the output directory exists
                string directory = Path.GetDirectoryName(jsonPath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                // Write JSON to file
                File.WriteAllText(jsonPath, json);
                Console.WriteLine($"Protection settings exported to '{jsonPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}