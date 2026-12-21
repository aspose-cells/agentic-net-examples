// Title: Add a running total column with SUM formula using Aspose.Cells in C# (.NET)
// Common Searches: C# Aspose.Cells insert column and calculate cumulative sum in Excel | How to create a running total column with SUM formula using Aspose.Cells for .NET | Aspose.Cells .NET example for adding a running total to an existing worksheet | Programmatically generate cumulative totals in Excel with Aspose.Cells C# | Insert new column and apply SUM($B$2:B2) formula using Aspose.Cells
// Tags: Aspose.Cells InsertColumn cumulative sum | Aspose.Cells SUM formula running total | C# generate running total Excel worksheet | Aspose.Cells calculate cumulative totals | Excel worksheet add running total column .NET

using System;
using System.IO;
using Aspose.Cells;

namespace RunningTotalDemo
{
    // The sample loads an existing workbook (or creates one), inserts a new column after the numeric "Amount" column, sets a "Running Total" header, writes a SUM formula like =SUM($B$2:B2) into each data row to compute cumulative totals, forces a full formula recalculation, and saves the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPath = "output_with_running_total.xlsx";

            Workbook workbook = null;
            Worksheet worksheet = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a sample workbook
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook...");

                    workbook = new Workbook();
                    worksheet = workbook.Worksheets[0];
                    worksheet.Name = "Data";

                    // Sample header
                    worksheet.Cells[0, 0].PutValue("Item");
                    worksheet.Cells[0, 1].PutValue("Amount");

                    // Sample data rows
                    string[] items = { "A", "B", "C", "D", "E" };
                    double[] amounts = { 10, 20, 15, 30, 25 };

                    for (int i = 0; i < items.Length; i++)
                    {
                        int row = i + 1; // Data starts at row index 1 (Excel row 2)
                        worksheet.Cells[row, 0].PutValue(items[i]);
                        worksheet.Cells[row, 1].PutValue(amounts[i]);
                    }

                    // Save the sample workbook so the user can see the original data
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved as \"{inputPath}\".");
                }

                // Ensure we have a reference to the first worksheet
                if (worksheet == null)
                {
                    worksheet = workbook.Worksheets[0];
                }

                // Identify the column that contains the values to be summed (e.g., "Amount")
                // For this demo we assume the second column (index 1) holds the numeric data.
                int amountColumnIndex = 1;

                // Insert a new column right after the amount column to hold the running total
                int runningTotalColumnIndex = amountColumnIndex + 1;
                // Insert one column and copy the style from the adjacent column (true)
                worksheet.Cells.InsertColumn(runningTotalColumnIndex, true);
                Console.WriteLine($"Inserted new column at index {runningTotalColumnIndex} for running total.");

                // Set header for the running total column
                worksheet.Cells[0, runningTotalColumnIndex].PutValue("Running Total");

                // Determine the Excel column letter for the amount column (used in formulas)
                string amountColumnLetter = CellsHelper.ColumnIndexToName(amountColumnIndex);

                // Apply the running total formula to each data row
                int firstDataRow = 1; // Row index where data starts (Excel row 2)
                int lastDataRow = worksheet.Cells.MaxDataRow; // Last row that contains data

                for (int row = firstDataRow; row <= lastDataRow; row++)
                {
                    // Excel row numbers are 1‑based, so add 1 to the zero‑based index
                    int excelRowNumber = row + 1;

                    // Formula: =SUM($B$2:B2) where B is the amount column
                    string formula = $"SUM(${amountColumnLetter}$2:${amountColumnLetter}${excelRowNumber})";

                    worksheet.Cells[row, runningTotalColumnIndex].Formula = formula;
                }

                // Recalculate all formulas so the running totals are materialized
                workbook.CalculateFormula();

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook with running total saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
