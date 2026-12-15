// Title: Set a specific row height and auto‑fit the following row with wrapped text using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set row height to specific points | auto fit row after enabling text wrap Aspose.Cells .NET | how to use worksheet.AutoFitRow for wrapped content in C# | programmatically adjust row height then auto‑fit next row Aspose.Cells | save workbook as .xlsx after row height changes using Aspose.Cells
// Tags: set row height Aspose.Cells C# | auto‑fit row based on wrapped text Aspose.Cells | worksheet.AutoFitRow usage .NET | apply text wrap style Aspose.Cells | save workbook as xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace RowHeightAutoFitDemo
{
    // The example creates a new workbook, sets the first row height to 30 points, writes a long string to cell A2, enables text wrapping, displays the second row height before and after calling worksheet.AutoFitRow(1), and saves the file as RowHeightAutoFitDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Access the rows collection
                RowCollection rows = worksheet.Cells.Rows;

                // 1. Set a specific height for the first row (row index 0)
                rows[0].Height = 30; // Height in points
                Console.WriteLine($"Row 0 height set to: {rows[0].Height}");

                // 2. Populate the second row (row index 1) with long text that requires wrapping
                Cell cell = worksheet.Cells["A2"]; // A2 corresponds to row index 1, column index 0
                cell.PutValue("This is a very long piece of text that will demonstrate how AutoFitRow adjusts the row height based on its content. It should wrap and increase the row height accordingly.");

                // Enable text wrapping for the cell
                Style style = cell.GetStyle();
                style.IsTextWrapped = true;
                cell.SetStyle(style);

                // Display the height of row 1 before auto‑fit
                Console.WriteLine($"Row 1 height before AutoFitRow: {rows[1].Height}");

                // 3. Auto‑fit the second row based on its content
                worksheet.AutoFitRow(1); // Row index is zero‑based

                // Display the height of row 1 after auto‑fit
                Console.WriteLine($"Row 1 height after AutoFitRow: {rows[1].Height}");

                // 4. Save the workbook to a file
                string outputPath = "RowHeightAutoFitDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
