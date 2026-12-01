// Title: Create a macro‑free Excel report of all cells formatted with the Hyperlink theme color using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# list cells that use Hyperlink theme color | Generate Excel report of hyperlink‑styled cells without macros using Aspose | How to export addresses of cells with Hyperlink font color in C# Aspose.Cells | Create summary workbook of cells formatted with Hyperlink theme in .NET | Find and save cells using Hyperlink theme color in an Excel file with Aspose.Cells
// Tags: hyperlink theme color cell extraction Aspose.Cells | macro‑free Excel report generation C# | enumerate styled cells across worksheets Aspose.Cells | export cell address and displayed value Aspose.Cells | detect font theme color Hyperlink in Excel C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// Uses Aspose.Cells for .NET to load a workbook, scans every worksheet for cells whose font ThemeColor is set to Hyperlink, and writes a new macro‑free Excel file that lists the source worksheet name, cell address, and the cell's displayed value. The report includes a styled header and auto‑fits columns.
class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length < 1)
        {
            Console.WriteLine("Usage: Program.exe <input_excel_file_path> [output_report_path]");
            return;
        }

        string inputPath = args[0];
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        string outputPath;
        if (args.Length >= 2)
        {
            outputPath = args[1];
        }
        else
        {
            string inputDir = Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory();
            outputPath = Path.Combine(inputDir, "HyperlinkThemeReport.xlsx");
        }

        try
        {
            // Load the source workbook (macro‑free or macro‑enabled – macros are ignored by default)
            Workbook sourceWorkbook = new Workbook(inputPath);

            // Create a new workbook for the report
            Workbook reportWorkbook = new Workbook();
            Worksheet reportSheet = reportWorkbook.Worksheets[0];
            Cells reportCells = reportSheet.Cells;

            // Write header row
            reportCells["A1"].PutValue("Source Worksheet");
            reportCells["B1"].PutValue("Cell Address");
            reportCells["C1"].PutValue("Cell Value");

            // Apply a simple style to the header for readability
            Style headerStyle = reportWorkbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent1, 0);
            headerStyle.Pattern = BackgroundType.Solid;
            reportSheet.Cells.CreateRange("A1:C1").SetStyle(headerStyle);

            int reportRow = 1; // zero‑based index; row 0 already used for header

            // Iterate through each worksheet and each used cell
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
                        // Retrieve the cell's style
                        Style style = cell.GetStyle();

                        // Font may have a ThemeColor; check if it matches Hyperlink
                        ThemeColor fontTheme = style.Font.ThemeColor;
                        if (fontTheme != null && fontTheme.ColorType == ThemeColorType.Hyperlink)
                        {
                            // Record this cell in the report
                            reportRow++;
                            reportCells[reportRow, 0].PutValue(ws.Name);
                            reportCells[reportRow, 1].PutValue(cell.Name); // e.g., "B5"
                            // Use the cell's displayed string value
                            reportCells[reportRow, 2].PutValue(cell.StringValue);
                        }
                    }
                }
            }

            // Auto‑fit columns for better appearance
            reportSheet.AutoFitColumns();

            // Save the report
            reportWorkbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Report generated successfully: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An unexpected error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
