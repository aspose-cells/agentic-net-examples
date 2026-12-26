using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace TabIdUpdater
{
    class Program
    {
        // Record for a single worksheet change
        private class ChangeRecord
        {
            public string FilePath { get; set; }
            public string WorksheetName { get; set; }
            public int OldTabId { get; set; }
            public int NewTabId { get; set; }
        }

        static void Main(string[] args)
        {
            // Determine the directory to process
            string targetDirectory;
            if (args.Length > 0 && Directory.Exists(args[0]))
            {
                targetDirectory = args[0];
            }
            else
            {
                targetDirectory = Directory.GetCurrentDirectory();
                Console.WriteLine($"No valid directory argument supplied. Using current directory: {targetDirectory}");
            }

            // Supported Excel extensions
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsb", ".xlsm" };

            // Collect all change records
            List<ChangeRecord> changes = new List<ChangeRecord>();

            // Process each Excel file
            foreach (string filePath in Directory.EnumerateFiles(targetDirectory, "*.*", SearchOption.TopDirectoryOnly))
            {
                if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                {
                    // Skip non‑Excel files
                    continue;
                }

                Console.WriteLine($"Processing file: {Path.GetFileName(filePath)}");
                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Iterate through worksheets
                    for (int i = 0; i < workbook.Worksheets.Count; i++)
                    {
                        Worksheet ws = workbook.Worksheets[i];
                        int oldTabId = ws.TabId;
                        int newTabId = i + 1; // Simple deterministic new ID (1‑based index)

                        if (oldTabId != newTabId)
                        {
                            ws.TabId = newTabId;
                            changes.Add(new ChangeRecord
                            {
                                FilePath = filePath,
                                WorksheetName = ws.Name,
                                OldTabId = oldTabId,
                                NewTabId = newTabId
                            });
                            Console.WriteLine($"  Worksheet \"{ws.Name}\": TabId changed from {oldTabId} to {newTabId}");
                        }
                    }

                    // Save the workbook back to the same file (overwrites)
                    workbook.Save(filePath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"ERROR processing file \"{filePath}\": {ex.Message}");
                }
            }

            // Write summary CSV
            string summaryPath = Path.Combine(targetDirectory, "TabIdUpdateSummary.csv");
            try
            {
                using (var writer = new StreamWriter(summaryPath, false, Encoding.UTF8))
                {
                    // Header
                    writer.WriteLine("FilePath,WorksheetName,OldTabId,NewTabId");

                    // Data rows
                    foreach (var rec in changes)
                    {
                        // Escape commas in file path or worksheet name if needed
                        string fileEscaped = EscapeCsvField(rec.FilePath);
                        string sheetEscaped = EscapeCsvField(rec.WorksheetName);
                        writer.WriteLine($"{fileEscaped},{sheetEscaped},{rec.OldTabId},{rec.NewTabId}");
                    }
                }

                Console.WriteLine($"Summary CSV written to: {summaryPath}");
                Console.WriteLine($"Total worksheets updated: {changes.Count}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"ERROR writing summary CSV: {ex.Message}");
            }
        }

        // Helper to escape CSV fields containing commas, quotes or newlines
        private static string EscapeCsvField(string field)
        {
            if (field == null)
                return "";

            bool mustEscape = field.Contains(",") || field.Contains("\"") || field.Contains("\r") || field.Contains("\n");
            if (!mustEscape)
                return field;

            var sb = new StringBuilder();
            sb.Append('"');
            foreach (char c in field)
            {
                if (c == '"')
                    sb.Append("\"\""); // escape double quote
                else
                    sb.Append(c);
            }
            sb.Append('"');
            return sb.ToString();
        }
    }
}