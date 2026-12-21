// Title: Generate an Excel slicer audit report listing slicer name, size (points), and linked table using Aspose.Cells for .NET (C#)
// Common Searches: how to list all slicers in an Excel workbook with Aspose.Cells C# | C# code to export slicer name, width and height to a new worksheet using Aspose.Cells | retrieve slicer linked table name from a pivot cache with Aspose.Cells .NET | create slicer audit report Excel file programmatically in C# | Aspose.Cells generate slicer properties report for multiple worksheets
// Tags: Aspose.Cells slicer audit workbook generation | C# extract slicer dimensions Aspose.Cells | Aspose.Cells retrieve slicer cache name | Excel slicer property enumeration Aspose.Cells | automate slicer metadata export .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Pivot;

namespace SlicerAuditReport
{
    // The C# program loads a source workbook, creates a new workbook named SlicerReport, iterates through each worksheet's SlicerCollection, and for every slicer records its Name, Shape width and height (in points), and the SlicerCache name as the linked table. It writes these details along with the worksheet name into the report sheet, auto‑fits columns, and saves the audit report to the specified location.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the source workbook (required).
        /// args[1] - Path where the audit report workbook will be saved (optional). If omitted, the report will be saved as "SlicerAuditReport.xlsx" in the current directory.
        /// </param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args == null || args.Length == 0 || string.IsNullOrWhiteSpace(args[0]))
            {
                Console.WriteLine("Usage: SlicerAuditReport <sourceWorkbookPath> [reportWorkbookPath]");
                return;
            }

            string sourcePath = args[0];
            string reportPath = args.Length > 1 && !string.IsNullOrWhiteSpace(args[1])
                ? args[1]
                : Path.Combine(Directory.GetCurrentDirectory(), "SlicerAuditReport.xlsx");

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source workbook not found at \"{sourcePath}\"");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook sourceWorkbook = new Workbook(sourcePath);

                // Create a new workbook that will hold the audit report
                Workbook reportWorkbook = new Workbook();
                reportWorkbook.Worksheets.Clear(); // remove default sheet
                Worksheet reportSheet = reportWorkbook.Worksheets.Add("SlicerReport");

                // Write header row
                Cells reportCells = reportSheet.Cells;
                reportCells[0, 0].PutValue("Worksheet");
                reportCells[0, 1].PutValue("Slicer Title");
                reportCells[0, 2].PutValue("Width (points)");
                reportCells[0, 3].PutValue("Height (points)");
                reportCells[0, 4].PutValue("Linked Table Name");
                reportCells[0, 5].PutValue("Linked Column Name");

                // Apply a simple style to the header
                Style headerStyle = reportWorkbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                StyleFlag flag = new StyleFlag { FontBold = true };
                reportCells.CreateRange(0, 0, 1, 6).ApplyStyle(headerStyle, flag);

                int reportRow = 1; // start after header

                // Iterate through each worksheet in the source workbook
                foreach (Worksheet ws in sourceWorkbook.Worksheets)
                {
                    SlicerCollection slicers = ws.Slicers;
                    if (slicers == null || slicers.Count == 0)
                        continue;

                    for (int i = 0; i < slicers.Count; i++)
                    {
                        Slicer slicer = slicers[i];

                        // Title – the slicer’s name property is the most reliable identifier
                        string title = slicer.Name ?? string.Empty;

                        // Size – use Shape.WidthPt / HeightPt (points)
                        double width = slicer.Shape?.WidthPt ?? 0;
                        double height = slicer.Shape?.HeightPt ?? 0;

                        // Linked table/column – fallback to empty strings if not available
                        string linkedTable = string.Empty;
                        string linkedColumn = string.Empty;

                        try
                        {
                            SlicerCache cache = slicer.SlicerCache;
                            if (cache != null)
                            {
                                // Use cache name as a best‑effort representation of the linked table
                                linkedTable = cache.Name ?? string.Empty;
                                // Column name is not directly exposed in this API version; leave empty
                            }
                        }
                        catch (Exception exCache)
                        {
                            Console.WriteLine($"Warning: Unable to retrieve linked table for slicer \"{title}\" on sheet \"{ws.Name}\". Details: {exCache.Message}");
                        }

                        // Write the information into the report sheet
                        reportCells[reportRow, 0].PutValue(ws.Name);
                        reportCells[reportRow, 1].PutValue(title);
                        reportCells[reportRow, 2].PutValue(width);
                        reportCells[reportRow, 3].PutValue(height);
                        reportCells[reportRow, 4].PutValue(linkedTable);
                        reportCells[reportRow, 5].PutValue(linkedColumn);

                        reportRow++;
                    }
                }

                // Auto-fit columns for better readability
                reportSheet.AutoFitColumns();

                // Save the report workbook
                reportWorkbook.Save(reportPath);
                Console.WriteLine($"Slicer audit report successfully generated at \"{reportPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while generating the report: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
