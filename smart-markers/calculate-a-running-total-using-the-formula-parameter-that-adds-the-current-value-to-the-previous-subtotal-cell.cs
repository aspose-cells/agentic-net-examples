// Title: Create a running total column in an Excel worksheet using Aspose.Cells Formula with relative references in C#
// Common Searches: Aspose.Cells C# set formula for cumulative sum across rows | how to calculate running total in Excel using Aspose.Cells Formula property | C# example of using relative cell reference for previous subtotal with Aspose.Cells | programmatically add running total column to workbook with Aspose.Cells .NET | Aspose.Cells calculate cumulative totals without manual iteration
// Tags: cumulative sum formula Aspose.Cells C# | relative cell reference in Aspose.Cells formulas | running total column Excel Aspose.Cells | calculate formulas workbook Aspose.Cells .NET | populate worksheet with dynamic totals Aspose.Cells

using System;
using Aspose.Cells;

namespace RunningTotalExample
{
    // The sample creates a new workbook, writes numeric values to column A, adds headers, and assigns formulas to column B that compute a running total by referencing the previous subtotal cell (B) and the current value (A). After invoking workbook.CalculateFormula(), it prints each row's value and running total, then saves the file as RunningTotal.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook.
            Workbook workbook = new Workbook();

            // Access the first worksheet.
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Sample data: values in column A (index 0) starting from row 1 (zero‑based index).
            double[] values = { 120.5, 85.0, 47.25, 200.0, 33.75 };

            // Populate column A with the sample values.
            for (int i = 0; i < values.Length; i++)
            {
                // Row index i+1 because we will place a header in row 0.
                cells[i + 1, 0].PutValue(values[i]);
            }

            // Add a header for clarity.
            cells[0, 0].PutValue("Value");
            cells[0, 1].PutValue("Running Total");

            // Set the running total formula in column B.
            // B2 = A2 (first data row)
            // B3 = B2 + A3, B4 = B3 + A4, etc.
            // Use relative reference for the previous subtotal cell.
            for (int i = 1; i <= values.Length; i++)
            {
                if (i == 1)
                {
                    // First row: running total equals the first value.
                    cells[i, 1].Formula = $"=A{i + 1}";
                }
                else
                {
                    // Subsequent rows: previous total + current value.
                    // Previous total is in B{i}, current value is in A{i+1}
                    cells[i, 1].Formula = $"=B{i}+A{i + 1}";
                }
            }

            // Calculate all formulas in the workbook.
            workbook.CalculateFormula();

            // Output the results to the console.
            Console.WriteLine("Row\tValue\tRunning Total");
            for (int i = 1; i <= values.Length; i++)
            {
                double val = cells[i, 0].DoubleValue;
                double total = cells[i, 1].DoubleValue;
                Console.WriteLine($"{i}\t{val}\t{total}");
            }

            // Save the workbook to a file.
            string outputPath = "RunningTotal.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to: {outputPath}");
        }
    }
}
