// Title: How to add a running‑total column with a previous‑row reference using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set formula for cumulative sum that references previous row | Create running total column in Excel workbook programmatically with Aspose.Cells | C# example of dynamic formula =C{row-1}+B{row} using Aspose.Cells | Calculate cumulative totals in .xlsx file with Aspose.Cells .NET API | Insert previous‑row cell reference in Excel formula via Aspose.Cells C# code
// Tags: cumulative sum formula Aspose.Cells .NET | previous row cell reference Excel C# | set running total column programmatically | dynamic Excel formula generation Aspose.Cells | calculate running totals workbook save xlsx

using System;
using Aspose.Cells;

namespace AsposeCellsRunningTotalDemo
{
    // The example creates a new workbook, adds Item, Amount, and Running Total headers, populates sample data, and assigns a formula to each Running Total cell that either mirrors the amount for the first row or adds the current amount to the previous row's total (e.g., =C2+B3). It then calculates all formulas, prints the results, and saves the file as RunningTotalDemo.xlsx.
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

                // Header row
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Amount");
                cells["C1"].PutValue("Running Total");

                // Sample data (you can replace this with any dynamic source)
                string[] items = { "Apple", "Orange", "Banana", "Grapes", "Mango" };
                double[] amounts = { 2.5, 1.8, 3.0, 4.2, 5.5 };

                // Populate data rows starting from row index 1 (Excel row 2)
                for (int i = 0; i < items.Length; i++)
                {
                    int excelRow = i + 2; // Excel rows are 1‑based; row 2 is the first data row

                    // Item name
                    cells[$"A{excelRow}"].PutValue(items[i]);

                    // Amount
                    cells[$"B{excelRow}"].PutValue(amounts[i]);

                    // Running total formula
                    if (i == 0)
                    {
                        // First row: running total equals the amount itself
                        cells[$"C{excelRow}"].Formula = $"=B{excelRow}";
                    }
                    else
                    {
                        // Subsequent rows: previous total + current amount
                        int previousRow = excelRow - 1;
                        cells[$"C{excelRow}"].Formula = $"=C{previousRow}+B{excelRow}";
                    }
                }

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Optional: display the calculated running totals in the console
                Console.WriteLine("Item\tAmount\tRunning Total");
                for (int i = 0; i < items.Length; i++)
                {
                    int excelRow = i + 2;
                    string item = cells[$"A{excelRow}"].StringValue;
                    double amount = cells[$"B{excelRow}"].DoubleValue;
                    double runningTotal = cells[$"C{excelRow}"].DoubleValue;
                    Console.WriteLine($"{item}\t{amount}\t{runningTotal}");
                }

                // Save the workbook to a file
                string outputPath = "RunningTotalDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while generating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
