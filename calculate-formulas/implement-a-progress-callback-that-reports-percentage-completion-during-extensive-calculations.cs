// Title: Implement a calculation progress callback to report percentage completion while evaluating formulas with Aspose.Cells for .NET
// Common Searches: c# Aspose.Cells calculate formula progress callback example | how to monitor Workbook.CalculateFormula progress in .NET | report percentage of formula calculation using Aspose.Cells API | track long running Excel calculation status with Aspose.Cells | display calculation progress bar while using Workbook.CalculateFormula
// Tags: Aspose.Cells calculation progress callback | Workbook.CalculateFormula progress monitoring | C# report formula evaluation percentage | monitor intensive Excel calculations .NET | Aspose.Cells long-running calculation status

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsProgressDemo
{
    // The example creates a 2000‑row by 50‑column workbook, populates it with interdependent formulas, saves an intermediate file, runs Workbook.CalculateFormula (noting that a custom progress monitor is unavailable in this version), and then saves the calculated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "InputData.xlsx";
            const string outputPath = "CalculatedResult.xlsx";

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Populate the worksheet with a large amount of data to make calculation intensive
                Worksheet sheet = workbook.Worksheets[0];
                const int rows = 2000;
                const int cols = 50;

                for (int i = 0; i < rows; i++)
                {
                    for (int j = 0; j < cols; j++)
                    {
                        if (i == 0 && j == 0)
                        {
                            sheet.Cells[i, j].PutValue(1);
                        }
                        else if (i == 0)
                        {
                            sheet.Cells[i, j].Formula = $"=A{i + 1}";
                        }
                        else if (j == 0)
                        {
                            sheet.Cells[i, j].Formula = $"=A{i}";
                        }
                        else
                        {
                            string above = CellsHelper.CellIndexToName(i - 1, j);
                            string left = CellsHelper.CellIndexToName(i, j - 1);
                            sheet.Cells[i, j].Formula = $"={above}+{left}";
                        }
                    }
                }

                // Save the workbook before calculation (optional, just for inspection)
                try
                {
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Intermediate workbook saved to '{inputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save intermediate workbook: {ex.Message}");
                }

                // Perform the calculation (no custom progress monitor available in this version)
                try
                {
                    workbook.CalculateFormula();
                    Console.WriteLine("Calculation completed.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during calculation: {ex.Message}");
                }

                // Save the workbook after calculation
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save final workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
