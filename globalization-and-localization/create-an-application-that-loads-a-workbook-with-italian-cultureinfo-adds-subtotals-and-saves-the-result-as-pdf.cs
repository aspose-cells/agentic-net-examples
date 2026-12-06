// Title: Create a C# program that loads an Excel workbook with Italian (it-IT) culture, adds sum subtotals, and exports it to PDF using Aspose.Cells
// Common Searches: how to apply sum subtotals to an Excel sheet with Aspose.Cells in C# | set workbook culture to Italian it-IT using Aspose.Cells .NET | export Excel workbook with subtotals to PDF with Aspose.Cells C# | Aspose.Cells subtotal example grouping by first column | convert localized Excel file to PDF after adding subtotals in C#
// Tags: Italian cultureinfo workbook Aspose.Cells | add sum subtotals Aspose.Cells C# | subtotal grouping column Aspose.Cells | export workbook to PDF Aspose.Cells | globalization Excel Aspose.Cells .NET

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

// The sample loads an Excel file, sets the workbook's CultureInfo to Italian (it-IT), determines the used data range, applies a sum subtotal grouped by the first column on the second column, and saves the result as a PDF using Aspose.Cells for .NET.
class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed or pass via command‑line arguments
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        try
        {
            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Input file not found: '{inputPath}'");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Set the workbook culture to Italian (Italy)
            workbook.Settings.CultureInfo = new CultureInfo("it-IT");

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Determine the data range
            int startRow = sheet.Cells.MinDataRow;
            int endRow = sheet.Cells.MaxDataRow;
            int startColumn = sheet.Cells.MinDataColumn;
            int endColumn = sheet.Cells.MaxDataColumn;

            // Define the area that contains the data
            CellArea area = new CellArea
            {
                StartRow = startRow,
                StartColumn = startColumn,
                EndRow = endRow,
                EndColumn = endColumn
            };

            // Column to group by (0‑based). Example: group by column A (index 0)
            int groupBy = 0;

            // Columns on which subtotals will be calculated (e.g., column B – index 1)
            int[] subtotalColumns = new int[] { 1 };

            // Apply subtotals to the defined area
            // Parameters: area, groupBy, function, subtotalColumns, replace, summaryBelowData, pageBreaks
            sheet.Cells.Subtotal(area, groupBy, ConsolidationFunction.Sum, subtotalColumns, true, true, true);

            // Save the workbook as PDF
            workbook.Save(outputPath, SaveFormat.Pdf);

            Console.WriteLine($"Workbook loaded from '{inputPath}', subtotals added, and saved as PDF to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
