// Title: Generate a subtotal for the complete data set using Cells.Subtotal with a dynamically calculated last used row in Aspose.Cells for .NET (C#)
// Common Searches: how to calculate the last used row and apply Cells.Subtotal in Aspose.Cells C# | Aspose.Cells subtotal entire range without hard‑coding row numbers | C# example of grouping by column and summing with Cells.Subtotal overload | using CellArea with MaxDataRow to create subtotals in an Excel workbook via Aspose.Cells | apply subtotal and keep page breaks off in Aspose.Cells .NET
// Tags: Cells.Subtotal with dynamic CellArea | determine last used row Aspose.Cells C# | group by column sum subtotal Aspose.Cells | auto‑range subtotal Excel workbook .NET | save workbook as Xlsx after subtotal Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSubtotalDemo
{
    // The sample creates a workbook, fills columns A and B with category and amount data, uses cells.MaxDataRow to find the last occupied row, builds a CellArea covering the full data range, and calls cells.Subtotal to group by the first column and sum the second column across the entire sheet before saving the file as SubtotalDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate sample data
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Amount");

                string[] categories = { "A", "A", "B", "B", "B", "C", "C", "C", "C" };
                double[] amounts = { 100, 150, 200, 250, 300, 400, 450, 500, 550 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int rowIndex = i + 1; // +1 because row 0 is the header
                    cells[rowIndex, 0].PutValue(categories[i]);   // Column A
                    cells[rowIndex, 1].PutValue(amounts[i]);     // Column B
                }

                // Determine the last used row (zero‑based index)
                int lastUsedRow = cells.MaxDataRow;
                Console.WriteLine($"Last used row index (zero‑based): {lastUsedRow}");

                // Apply subtotal over the full range using the correct overload
                // Group by first column (0), sum the second column (index 1)
                CellArea area = CellArea.CreateCellArea(0, 0, lastUsedRow, 1);
                cells.Subtotal(
                    area,
                    groupBy: 0,
                    function: ConsolidationFunction.Sum,
                    totalList: new int[] { 1 },
                    replace: false,
                    pageBreaks: false,
                    summaryBelowData: true);

                // Save the workbook
                string outputPath = "SubtotalDemo.xlsx";

                // Ensure the directory exists before saving
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the subtotal:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
