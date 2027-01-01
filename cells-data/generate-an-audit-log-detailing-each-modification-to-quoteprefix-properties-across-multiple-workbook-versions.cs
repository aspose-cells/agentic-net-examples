// Title: C# code to generate an audit log of QuotePrefix flag changes across sequential Excel workbook versions using Aspose.Cells
// Common Searches: how to log QuotePrefix flag changes between Excel file versions in C# with Aspose.Cells | compare cell style QuotePrefix property across multiple .xlsx files using Aspose.Cells | create an audit trail for Excel cell QuotePrefix modifications in .NET | detect added or removed cells with QuotePrefix true when iterating workbook versions | generate a text report of QuotePrefix changes in Aspose.Cells workbook comparison
// Tags: Aspose.Cells track QuotePrefix flag across workbook versions | C# compare cell style properties between .xlsx files | generate Excel audit log for cell style changes | detect QuotePrefix modifications in Excel using .NET | audit cell style flags with Aspose.Cells | log added or removed cells having QuotePrefix true

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using Aspose.Cells;

namespace QuotePrefixAuditLog
{
    // The example scans a folder of sequentially named .xlsx files, loads each workbook with Aspose.Cells, reads the QuotePrefix flag from every cell’s style within the used range, and compares the flag values to the previous version. It records toggles, newly added cells where QuotePrefix is true, and removed cells that previously had the flag set, writing a detailed audit log to a text file.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Configuration
            // -----------------------------------------------------------------
            // Folder that contains the workbook versions. Files are expected to be
            // named in a way that sorting alphabetically reflects version order
            // (e.g., v01.xlsx, v02.xlsx, ...).
            string workbooksFolder = @"C:\Workbooks\Versions";

            // Output audit log file
            string auditLogPath = Path.Combine(workbooksFolder, "QuotePrefixAuditLog.txt");

            // -----------------------------------------------------------------
            // Validate input folder
            // -----------------------------------------------------------------
            if (!Directory.Exists(workbooksFolder))
            {
                Console.WriteLine($"Error: Folder \"{workbooksFolder}\" does not exist.");
                return;
            }

            // Gather workbook files (only .xlsx for this demo)
            string[] workbookFiles = Directory.GetFiles(workbooksFolder, "*.xlsx")
                                              .OrderBy(f => f) // alphabetical order = version order
                                              .ToArray();

            if (workbookFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in \"{workbooksFolder}\".");
                return;
            }

            // -----------------------------------------------------------------
            // Prepare audit log builder
            // -----------------------------------------------------------------
            var logBuilder = new StringBuilder();
            logBuilder.AppendLine("QuotePrefix Audit Log");
            logBuilder.AppendLine($"Generated on {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
            logBuilder.AppendLine(new string('=', 60));
            logBuilder.AppendLine();

            // -----------------------------------------------------------------
            // Process each workbook version
            // -----------------------------------------------------------------
            // Holds the QuotePrefix state of the previous version.
            // Key: "SheetName!CellAddress" (e.g., "Sheet1!A1")
            // Value: bool indicating QuotePrefix flag.
            Dictionary<string, bool> previousState = null;

            for (int versionIndex = 0; versionIndex < workbookFiles.Length; versionIndex++)
            {
                string filePath = workbookFiles[versionIndex];
                string versionName = Path.GetFileNameWithoutExtension(filePath);

                Console.WriteLine($"Processing version {versionIndex + 1}/{workbookFiles.Length}: {versionName}");

                // Load workbook
                Workbook workbook;
                try
                {
                    workbook = new Workbook(filePath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load \"{filePath}\": {ex.Message}");
                    continue;
                }

                // Capture current state
                var currentState = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Determine the used range to avoid iterating over empty cells.
                    // If the sheet is completely empty, MaxDisplayRange will be null.
                    var usedRange = sheet.Cells.MaxDisplayRange;
                    if (usedRange == null)
                        continue;

                    int firstRow = usedRange.FirstRow;
                    int firstCol = usedRange.FirstColumn;
                    int rowCount = usedRange.RowCount;
                    int colCount = usedRange.ColumnCount;

                    for (int r = firstRow; r < firstRow + rowCount; r++)
                    {
                        for (int c = firstCol; c < firstCol + colCount; c++)
                        {
                            Cell cell = sheet.Cells[r, c];
                            // Some cells may be null (e.g., never accessed). Skip them.
                            if (cell == null)
                                continue;

                            // Retrieve the QuotePrefix flag from the cell's style.
                            // If the style is null (should not happen), treat as false.
                            bool quotePrefix = false;
                            try
                            {
                                Style style = cell.GetStyle();
                                quotePrefix = style?.QuotePrefix ?? false;
                            }
                            catch
                            {
                                // In case GetStyle throws for a corrupted cell, assume false.
                                quotePrefix = false;
                            }

                            string addressKey = $"{sheet.Name}!{cell.Name}";
                            currentState[addressKey] = quotePrefix;
                        }
                    }
                }

                // If this is not the first version, compare with previousState.
                if (previousState != null)
                {
                    // Detect modifications: cells present in both versions with different values.
                    var commonKeys = previousState.Keys.Intersect(currentState.Keys, StringComparer.OrdinalIgnoreCase);
                    foreach (string key in commonKeys)
                    {
                        bool oldValue = previousState[key];
                        bool newValue = currentState[key];
                        if (oldValue != newValue)
                        {
                            string logEntry = $"[Version: {versionName}] Cell {key} QuotePrefix changed from {oldValue} to {newValue}";
                            Console.WriteLine(logEntry);
                            logBuilder.AppendLine(logEntry);
                        }
                    }

                    // Detect newly added cells that have QuotePrefix = true (treated as a change from false).
                    var addedKeys = currentState.Keys.Except(previousState.Keys, StringComparer.OrdinalIgnoreCase);
                    foreach (string key in addedKeys)
                    {
                        bool newValue = currentState[key];
                        if (newValue) // only log when true, otherwise it's the default false.
                        {
                            string logEntry = $"[Version: {versionName}] Cell {key} QuotePrefix set to true (new cell)";
                            Console.WriteLine(logEntry);
                            logBuilder.AppendLine(logEntry);
                        }
                    }

                    // Detect removed cells that previously had QuotePrefix = true.
                    var removedKeys = previousState.Keys.Except(currentState.Keys, StringComparer.OrdinalIgnoreCase);
                    foreach (string key in removedKeys)
                    {
                        bool oldValue = previousState[key];
                        if (oldValue)
                        {
                            string logEntry = $"[Version: {versionName}] Cell {key} removed (previous QuotePrefix was true)";
                            Console.WriteLine(logEntry);
                            logBuilder.AppendLine(logEntry);
                        }
                    }
                }
                else
                {
                    // First version – just note cells that already have QuotePrefix = true.
                    foreach (var kvp in currentState.Where(kvp => kvp.Value))
                    {
                        string logEntry = $"[Version: {versionName}] Initial state – Cell {kvp.Key} QuotePrefix = true";
                        Console.WriteLine(logEntry);
                        logBuilder.AppendLine(logEntry);
                    }
                }

                // Prepare for next iteration
                previousState = currentState;
                Console.WriteLine(); // blank line for readability
            }

            // -----------------------------------------------------------------
            // Write audit log to file
            // -----------------------------------------------------------------
            try
            {
                File.WriteAllText(auditLogPath, logBuilder.ToString());
                Console.WriteLine($"Audit log successfully written to \"{auditLogPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write audit log: {ex.Message}");
            }
        }
    }
}
