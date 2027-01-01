// Title: How to clear the AutoFilter on column AJ and display all rows using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# remove AutoFilter criteria from column AJ | Programmatically clear an Excel column filter with Aspose.Cells .NET | Show all rows after clearing an AutoFilter using Aspose.Cells in C# | Reset a specific column filter in an Excel workbook via Aspose.Cells | C# code to clear AutoFilter on column AJ and refresh the worksheet
// Tags: clear auto filter column aj aspose.cells c# | reset excel autofilter criteria aspose.cells | display all rows after filter removal aspose.cells | worksheet autofilter refresh aspose.cells | c# aspose.cells remove column filter

using System;
using Aspose.Cells;

// The example loads or creates an Excel workbook, applies an AutoFilter that includes column AJ, then clears the filter criteria on column AJ by calling worksheet.AutoFilter.Filter(35, null), refreshes the filter to make all rows visible again, and saves the updated file.
class Program
{
    static void Main()
    {
        // Path to the input workbook. Change as needed.
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        Workbook workbook = null;

        // Try to load an existing workbook; if it doesn't exist, create a sample one.
        if (System.IO.File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load \"{inputPath}\": {ex.Message}");
                return;
            }
        }
        else
        {
            // Create a new workbook with sample data that includes column AJ (index 35)
            workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate header row (A1 to AJ1)
            for (int col = 0; col <= 35; col++)
            {
                cells[0, col].PutValue($"Header{col}");
            }

            // Populate some rows with data
            for (int row = 1; row <= 10; row++)
            {
                for (int col = 0; col <= 35; col++)
                {
                    cells[row, col].PutValue($"R{row}C{col}");
                }
            }

            // Apply an AutoFilter to the whole data range (including column AJ)
            sheet.AutoFilter.Range = $"A1:{CellIndexToName(35)}10";
            // Example filter: show only rows where column AJ contains "R5"
            sheet.AutoFilter.Filter(35, "R5");
            sheet.AutoFilter.Refresh();

            Console.WriteLine("Created sample workbook with an AutoFilter on column AJ.");
        }

        // Get the first worksheet (adjust if needed)
        Worksheet worksheet = workbook.Worksheets[0];

        // Ensure the worksheet has an AutoFilter applied; if not, set a range that includes column AJ.
        if (string.IsNullOrEmpty(worksheet.AutoFilter.Range))
        {
            // Determine the used range and expand it to include column AJ if necessary.
            int lastRow = worksheet.Cells.MaxDataRow;
            int lastCol = Math.Max(worksheet.Cells.MaxDataColumn, 35);
            string rangeAddress = $"A1:{CellIndexToName(lastCol)}{lastRow + 1}";
            worksheet.AutoFilter.Range = rangeAddress;
            Console.WriteLine($"AutoFilter range set to \"{rangeAddress}\".");
        }

        // Clear the filter criteria on column AJ (index 35).
        // Passing null as the criteria removes any existing filter for that column.
        try
        {
            worksheet.AutoFilter.Filter(35, null);
            // Refresh to apply the change and display all rows again.
            worksheet.AutoFilter.Refresh();
            Console.WriteLine("Cleared AutoFilter criteria on column AJ and displayed all rows.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while clearing filter on column AJ: {ex.Message}");
        }

        // Save the modified workbook.
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }

    // Helper method to convert zero‑based column index to Excel column name (e.g., 0 -> A, 35 -> AJ)
    private static string CellIndexToName(int columnIndex)
    {
        const string letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
        string name = string.Empty;
        int dividend = columnIndex + 1;

        while (dividend > 0)
        {
            int modulo = (dividend - 1) % 26;
            name = letters[modulo] + name;
            dividend = (dividend - modulo) / 26;
        }

        return name;
    }
}
