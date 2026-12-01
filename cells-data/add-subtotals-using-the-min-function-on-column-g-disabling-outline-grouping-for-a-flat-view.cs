// Title: Create flat MIN subtotals on column G using Aspose.Cells for .NET without outline grouping
// Common Searches: how to calculate minimum subtotal for a column in Aspose.Cells C# | Aspose.Cells C# subtotal function without outline grouping | add MIN subtotal to column G in an Excel file using Aspose.Cells .NET | disable outline grouping when applying subtotals with Aspose.Cells | C# example of Subtotal with ConsolidationFunction.Min in Aspose.Cells
// Tags: Aspose.Cells Subtotal MIN | C# flat subtotal view Aspose.Cells | Excel column G minimum subtotal | Aspose.Cells subtotal without outlines | Aspose.Cells auto-fit columns after subtotal

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSubtotalExample
{
    // The sample loads or creates an Excel workbook, fills it with test data, defines the used range, and applies a MIN subtotal on column G (index 6) grouped by the Category column. The Subtotal method replaces existing subtotals, avoids page breaks, and places summary rows below the data to produce a flat view without outline grouping. Columns are auto‑fitted before saving the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if the file exists; otherwise create a new one with sample data
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Header row
                    cells[0, 0].PutValue("ID");
                    cells[0, 1].PutValue("Category");
                    cells[0, 2].PutValue("Value");
                    cells[0, 3].PutValue("Date");
                    cells[0, 4].PutValue("Status");
                    cells[0, 5].PutValue("Notes");
                    cells[0, 6].PutValue("Amount"); // Column G (index 6)

                    // Sample data rows
                    for (int i = 1; i <= 20; i++)
                    {
                        cells[i, 0].PutValue(i);                                 // ID
                        cells[i, 1].PutValue(i % 2 == 0 ? "Even" : "Odd");      // Category
                        cells[i, 2].PutValue(i * 10);                           // Value
                        cells[i, 3].PutValue(DateTime.Today.AddDays(i));        // Date
                        cells[i, 4].PutValue(i % 3 == 0 ? "Closed" : "Open");  // Status
                        cells[i, 5].PutValue("Row " + i);                       // Notes
                        cells[i, 6].PutValue(i * 5.5);                          // Amount (Column G)
                    }
                }

                // Work with the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                Cells wsCells = worksheet.Cells;

                // Determine used range
                int firstRow = 0; // header row
                int lastRow = wsCells.MaxDataRow;
                int firstColumn = 0;
                int lastColumn = wsCells.MaxDataColumn;

                // Define the data area (including header)
                CellArea dataArea = CellArea.CreateCellArea(firstRow, firstColumn, lastRow, lastColumn);

                // Column G index (zero‑based)
                int columnGIndex = 6;

                // Group by "Category" column (index 1)
                int groupByColumnIndex = 1;

                // Apply subtotal: replace existing subtotals (true), no page breaks, summary rows below data (false)
                wsCells.Subtotal(
                    dataArea,
                    groupByColumnIndex,
                    ConsolidationFunction.Min,
                    new int[] { columnGIndex },
                    true,   // replace existing subtotals
                    false,  // pageBreaks
                    false   // summaryRowsBelowData
                );

                // Auto‑fit columns for better visibility (method belongs to Worksheet)
                for (int col = firstColumn; col <= lastColumn; col++)
                {
                    worksheet.AutoFitColumn(col);
                }

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Subtotal (MIN) on column G added successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
