// Title: Calculate cumulative running totals with Aspose.Cells C# by applying formulas while importing CSV data
// Common Searches: Aspose.Cells C# example to add a running total column when reading values from a CSV file | How to set a cell formula for cumulative sum in Aspose.Cells while importing data | C# code to compute running totals in Excel using the Formula property of Aspose.Cells | Import numeric CSV data into Excel and generate a running total column with Aspose.Cells | Aspose.Cells calculate cumulative sum across rows after loading CSV in .NET
// Tags: Aspose.Cells set formula for cumulative sum | import CSV values into Excel worksheet C# | running total column formula Aspose.Cells | calculate workbook formulas Aspose.Cells | Excel cumulative total example Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace RunningTotalExample
{
    // The sample reads numeric values from a CSV file, writes each value to column B of a new worksheet, assigns a running‑total formula to column C that references the previous total and the current value, forces formula calculation, saves the workbook as an XLSX file, and prints each row’s value and cumulative total to the console.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the CSV file containing data to import.
            // Expected format: each line contains a single numeric value (e.g., sales amount).
            // Example:
            // 100
            // 250
            // 175
            string csvPath = "data.csv";

            if (!File.Exists(csvPath))
            {
                Console.WriteLine($"Error: CSV file not found at '{csvPath}'.");
                return;
            }

            // Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Write header titles.
            cells["A1"].PutValue("Row");
            cells["B1"].PutValue("Value");
            cells["C1"].PutValue("Running Total");

            int currentRow = 2; // Excel rows are 1‑based; start after header.

            try
            {
                foreach (string line in File.ReadLines(csvPath))
                {
                    if (string.IsNullOrWhiteSpace(line))
                        continue; // Skip empty lines.

                    // Parse the numeric value.
                    if (!double.TryParse(line.Trim(), out double value))
                    {
                        Console.WriteLine($"Warning: Unable to parse '{line}' as a number. Skipping row {currentRow}.");
                        continue;
                    }

                    // Column A – row number (optional, for readability)
                    cells[$"A{currentRow}"].PutValue(currentRow - 1);

                    // Column B – the imported value.
                    cells[$"B{currentRow}"].PutValue(value);

                    // Column C – running total formula.
                    // For the first data row, the running total equals the value itself.
                    // For subsequent rows, use the formula: =C{prevRow}+B{currentRow}
                    if (currentRow == 2)
                    {
                        // First data row: running total = B2
                        cells[$"C{currentRow}"].Formula = $"=B{currentRow}";
                    }
                    else
                    {
                        // Subsequent rows: running total = previous total + current value
                        cells[$"C{currentRow}"].Formula = $"=C{currentRow - 1}+B{currentRow}";
                    }

                    currentRow++;
                }

                // After all formulas are set, calculate them.
                workbook.CalculateFormula();

                // Save the workbook.
                string outputPath = "RunningTotalResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Running totals:");

                // Display the calculated running totals in the console.
                for (int row = 2; row < currentRow; row++)
                {
                    string valueStr = cells[$"B{row}"].StringValue;
                    string totalStr = cells[$"C{row}"].StringValue;
                    Console.WriteLine($"Row {row - 1}: Value = {valueStr}, Running Total = {totalStr}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
