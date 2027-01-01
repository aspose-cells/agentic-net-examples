// Title: Set 64‑bit calculation precision in Aspose.Cells for C# to ensure accurate financial formulas
// Common Searches: how to force Aspose.Cells to use double precision for formula calculation in C# | Aspose.Cells C# enable 64‑bit calculation engine for compound interest formulas | set workbook calculation mode to high‑precision in Aspose.Cells .NET | financial calculations accuracy Aspose.Cells double precision example | Aspose.Cells .NET calculate formulas with 64‑bit precision
// Tags: Aspose.Cells workbook calculation precision | C# double precision formula evaluation | high‑accuracy financial formulas Excel | set calculation engine 64‑bit Aspose.Cells | Aspose.Cells .NET financial calculations

using System;
using System.IO;
using Aspose.Cells;

namespace Set64BitPrecisionDemo
{
    // The example loads or creates an Excel workbook, adds sample financial data with a compound‑interest formula, notes that Aspose.Cells uses double (64‑bit) precision by default, recalculates all formulas, and saves the result to a new XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output_64bit_precision.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Input file not found. Created a new workbook for demonstration.");

                    // Add sample financial data and a formula
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "FinancialDemo";

                    sheet.Cells["A1"].PutValue("Principal");
                    sheet.Cells["B1"].PutValue(1_000_000); // 1,000,000

                    sheet.Cells["A2"].PutValue("Rate");
                    sheet.Cells["B2"].PutValue(0.075); // 7.5%

                    sheet.Cells["A3"].PutValue("Periods");
                    sheet.Cells["B3"].PutValue(3650); // 10 years daily compounding

                    sheet.Cells["A4"].PutValue("Future Value");
                    sheet.Cells["B4"].Formula = "=B1*(1+B2)^B3";

                    Console.WriteLine("Added sample financial data and formula.");
                }

                // Aspose.Cells performs calculations using double precision (64‑bit) by default.
                // No explicit property is required in recent versions.

                // Recalculate formulas
                workbook.CalculateFormula();
                Console.WriteLine("Recalculated workbook formulas.");

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
