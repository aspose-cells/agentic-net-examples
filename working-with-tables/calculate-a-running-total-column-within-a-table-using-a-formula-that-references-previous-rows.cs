// Title: Create a running total column in an Excel worksheet using Aspose.Cells for .NET with a cumulative SUM formula
// Common Searches: how to add a cumulative running total column in Excel using Aspose.Cells C# | Aspose.Cells C# set SUM formula that references previous rows | calculate running total in a table column with Aspose.Cells .NET | use absolute cell reference in Aspose.Cells formula for cumulative sum | programmatically generate Excel file with running total column using Aspose.Cells
// Tags: cumulative sum formula Aspose.Cells | running total column Excel Aspose.Cells | absolute cell reference in Aspose.Cells formula | populate Excel table programmatically C# | evaluate worksheet formulas Aspose.Cells | save workbook to file Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace RunningTotalDemo
{
    // The example creates a new workbook, adds headers for Item, Amount, and Running Total, fills rows with sample data, inserts a cumulative SUM formula (e.g., =SUM($B$2:B3)) into each Running Total cell, calculates all formulas, prints the results, and saves the workbook as RunningTotalDemo.xlsx using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SalesData";

                // Define headers
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Amount");
                sheet.Cells["C1"].PutValue("Running Total");

                // Sample data
                string[] items = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                double[] amounts = { 120.5, 85.0, 47.25, 60.0, 30.75 };

                // Populate the table
                for (int i = 0; i < items.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    sheet.Cells[row, 0].PutValue(items[i]);      // Column A
                    sheet.Cells[row, 1].PutValue(amounts[i]);    // Column B
                }

                // Add running total formula in column C
                // Formula: =SUM($B$2:B2) for row 2, =SUM($B$2:B3) for row 3, etc.
                for (int i = 0; i < items.Length; i++)
                {
                    int row = i + 2;
                    // Absolute reference to the first amount cell ($B$2) and relative end cell (B{row})
                    string formula = $"=SUM($B$2:B{row})";
                    sheet.Cells[row, 2].Formula = formula;
                }

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Output the results to the console
                Console.WriteLine("Item\tAmount\tRunning Total");
                for (int i = 0; i < items.Length; i++)
                {
                    int row = i + 2;
                    string item = sheet.Cells[row, 0].StringValue;
                    double amount = sheet.Cells[row, 1].DoubleValue;
                    double runningTotal = sheet.Cells[row, 2].DoubleValue;
                    Console.WriteLine($"{item}\t{amount}\t{runningTotal}");
                }

                // Save the workbook to a file in the executable directory
                string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "RunningTotalDemo.xlsx");
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Print any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
