// Title: Apply subtotals with bottom‑positioned summary rows in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add subtotal rows below each group in Excel | How to set summaryPosition to bottom when using Worksheet.Cells.Subtotal in .NET | Create grouped subtotals with sum function using Aspose.Cells for .NET | Enable outline view for subtotal rows in an Aspose.Cells workbook | Save Excel file with bottom summary subtotals using Aspose.Cells C#
// Tags: Aspose.Cells subtotal bottom summary | C# worksheet subtotal by column | Excel subtotal sum Aspose.Cells | outline visibility Aspose.Cells | save workbook with subtotals xlsx

using System;
using Aspose.Cells;

// The example loads or creates an Excel workbook, defines the data range, and uses Worksheet.Cells.Subtotal to group rows by the first column, sum the second column, and insert summary rows at the bottom of each group. Outline visibility is enabled and the workbook is saved as an XLSX file with the applied subtotals.
class Program
{
    static void Main(string[] args)
    {
        // Path to the source workbook. If the file does not exist, sample data will be created.
        string inputPath = "input.xlsx";
        string outputPath = "output_subtotal.xlsx";

        Workbook workbook = null;

        if (System.IO.File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from '{inputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }
        }
        else
        {
            // Create a new workbook with sample data
            workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];
            ws.Name = "Data";

            // Header
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Amount");

            // Sample rows
            ws.Cells["A2"].PutValue("Group A");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["A3"].PutValue("Group B");
            ws.Cells["B3"].PutValue(200);
            ws.Cells["A4"].PutValue("Group A");
            ws.Cells["B4"].PutValue(80);
            ws.Cells["A5"].PutValue("Group B");
            ws.Cells["B5"].PutValue(150);
            ws.Cells["A6"].PutValue("Group A");
            ws.Cells["B6"].PutValue(100);

            Console.WriteLine("Created sample workbook because input file was not found.");
        }

        // Work on the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];

        // Define the range that contains the data (including header)
        // Assuming data starts at A1 and ends at the last used cell
        int lastRow = worksheet.Cells.MaxDataRow;
        int lastCol = worksheet.Cells.MaxDataColumn;
        string startCell = "A1";
        string endCell = CellsHelper.CellIndexToName(lastRow, lastCol);
        CellArea area = CellArea.CreateCellArea(startCell, endCell);

        // Apply subtotals:
        // - Group by the first column (Category) => groupBy = 0
        // - Use SUM function for the second column (Amount) => totalList = new int[] { 1 }
        // - Replace existing subtotals: false (add new)
        // - Insert page breaks between groups: false (not required for this demo)
        // - Summary rows placed below each group: true
        try
        {
            worksheet.Cells.Subtotal(
                area,
                0,                                 // Group by column A (zero‑based index)
                ConsolidationFunction.Sum,         // Sum the values
                new int[] { 1 },                   // Apply subtotal to column B
                false,                             // Do not replace existing subtotals
                false,                             // Do not insert page breaks
                true                               // Summary rows below data (bottom)
            );

            // Ensure outlines are visible so the summary rows are displayed
            worksheet.IsOutlineShown = true;

            // Optional: set the summary row position property for GridWeb scenarios
            // (not required for plain Workbook, but shown for completeness)
            // worksheet.IsSummaryRowBelow = true; // property exists on GridWorksheet, not Worksheet

            // Save the result
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Subtotal applied successfully. Output saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while applying subtotal: {ex.Message}");
        }
    }
}
