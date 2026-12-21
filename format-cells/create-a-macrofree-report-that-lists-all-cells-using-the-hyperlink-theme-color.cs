// Title: Create a macro‑free Excel report of all cells using the Hyperlink theme color with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells list cells that have the Hyperlink theme color without using macros | Generate a report of hyperlink‑styled cells in an Excel workbook using Aspose.Cells | How to extract cell addresses and values for Hyperlink theme color in Aspose.Cells .NET | Create a macro‑free Excel file that contains a summary of cells formatted with the Hyperlink theme | Aspose.Cells find cells by ThemeColorType.Hyperlink and export to new workbook in C#
// Tags: Aspose.Cells C# enumerate themed hyperlink cells | macro‑free workbook creation with Aspose.Cells | generate hyperlink‑styled cell summary report | ThemeColorType.Hyperlink cell detection | xlsx report export using Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace HyperlinkThemeColorReport
{
    // The example loads a source .xlsx workbook (macros are ignored), iterates through every worksheet and used cell, checks each cell's font ThemeColor for the Hyperlink type, collects the worksheet name, cell address, and displayed text of matching cells, creates a new macro‑free workbook, writes a header and the collected data to a sheet named "Hyperlink Cells", auto‑fits columns, and saves the report as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: HyperlinkThemeColorReport <source.xlsx> <report.xlsx>");
                return;
            }

            string sourcePath = args[0];
            string reportPath = args[1];

            // Verify source file existence
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the source workbook (macro‑free loading is default)
                Workbook sourceWorkbook = new Workbook(sourcePath);
                List<HyperlinkCellInfo> hyperlinkCells = new List<HyperlinkCellInfo>();

                // Iterate through all worksheets and used cells
                foreach (Worksheet ws in sourceWorkbook.Worksheets)
                {
                    Cells cells = ws.Cells;
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            if (cell == null) continue;

                            // Skip cells with no value
                            if (cell.Type == CellValueType.IsNull) continue;

                            Style style = cell.GetStyle();

                            // Font.ThemeColor holds the theme color applied to the font.
                            ThemeColor fontTheme = style.Font.ThemeColor;

                            if (fontTheme != null && fontTheme.ColorType == ThemeColorType.Hyperlink)
                            {
                                hyperlinkCells.Add(new HyperlinkCellInfo
                                {
                                    WorksheetName = ws.Name,
                                    Address = cell.Name, // e.g., "A1"
                                    Value = cell.StringValue // preserve displayed text
                                });
                            }
                        }
                    }
                }

                // Create the report workbook (macro‑free by default)
                Workbook reportWorkbook = new Workbook();
                Worksheet reportSheet = reportWorkbook.Worksheets[0];
                reportSheet.Name = "Hyperlink Cells";

                Cells reportCells = reportSheet.Cells;

                // Header row
                reportCells[0, 0].PutValue("Worksheet");
                reportCells[0, 1].PutValue("Cell Address");
                reportCells[0, 2].PutValue("Value");

                // Apply a simple style to the header for readability
                Style headerStyle = reportWorkbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent1, 0);
                headerStyle.Pattern = BackgroundType.Solid;
                reportSheet.Cells.CreateRange("A1:C1").SetStyle(headerStyle);

                // Populate report rows
                int reportRow = 1;
                foreach (var info in hyperlinkCells)
                {
                    reportCells[reportRow, 0].PutValue(info.WorksheetName);
                    reportCells[reportRow, 1].PutValue(info.Address);
                    reportCells[reportRow, 2].PutValue(info.Value);
                    reportRow++;
                }

                // Auto‑fit columns for better appearance
                reportSheet.AutoFitColumns();

                // Save the report
                reportWorkbook.Save(reportPath, SaveFormat.Xlsx);
                Console.WriteLine($"Report generated successfully. Total hyperlink‑styled cells found: {hyperlinkCells.Count}");
                Console.WriteLine($"Report saved to: {reportPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private class HyperlinkCellInfo
        {
            public string? WorksheetName { get; set; }
            public string? Address { get; set; }
            public string? Value { get; set; }
        }
    }
}
