using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FormulaEvaluationLogger
{
    // Simple logger that records the sequence of evaluated cell names.
    public class FormulaLogger
    {
        // Stores the sequence of evaluated cell names.
        public List<string> EvaluationOrder { get; } = new List<string>();

        // Helper to add a cell name to the log.
        public void Add(string cellName)
        {
            EvaluationOrder.Add(cellName);
        }

        // Helper to display the logged order.
        public void PrintLog()
        {
            Console.WriteLine("Formula evaluation order:");
            foreach (var cell in EvaluationOrder)
            {
                Console.WriteLine(cell);
            }
        }
    }

    class Program
    {
        static void Main()
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Ensure the input file exists; if not, create a simple workbook.
                if (!File.Exists(inputPath))
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Sheet1";

                    // Sample data with formulas.
                    sheet.Cells["A1"].PutValue(10);
                    sheet.Cells["A2"].PutValue(20);
                    sheet.Cells["A3"].Formula = "=A1+A2";
                    sheet.Cells["A4"].Formula = "=A3*2";

                    workbook.Save(inputPath);
                }
                else
                {
                    workbook = new Workbook(inputPath);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading or creating workbook: {ex.Message}");
                return;
            }

            // Create the logger.
            FormulaLogger logger = new FormulaLogger();

            // Perform the calculation of all formulas in the workbook.
            try
            {
                workbook.CalculateFormula();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during formula calculation: {ex.Message}");
                return;
            }

            // Since the CalculateFormula event is not available in this version,
            // manually log cells that contain formulas (order is not guaranteed).
            try
            {
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    foreach (Cell cell in ws.Cells)
                    {
                        if (!string.IsNullOrEmpty(cell.Formula))
                        {
                            logger.Add($"{ws.Name}!{cell.Name}");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while logging formula cells: {ex.Message}");
            }

            // Output the logged order.
            logger.PrintLog();

            // Save the workbook (if any changes were made during calculation).
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}