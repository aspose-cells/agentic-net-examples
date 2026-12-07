// Title: Switch workbook to Automatic calculation mode, recalculate formulas, and validate cell values using Aspose.Cells for .NET
// Common Searches: Aspose.Cells set workbook calculation mode to Automatic in C# | How to recalculate all formulas in an Excel file with Aspose.Cells .NET | Verify cell values before and after formula calculation using Aspose.Cells | C# program to load, recalculate, and save Excel workbook with Aspose.Cells | Compare pre‑calculation and post‑calculation cell values in Aspose.Cells
// Tags: automatic calculation mode Aspose.Cells | recalculate workbook formulas Aspose.Cells | capture pre‑calculation cell values C# | compare cell values after formula evaluation Aspose.Cells | save recalculated workbook Xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsCalculationDemo
{
    // The example loads an Excel workbook, changes its FormulaSettings.CalculationMode to Automatic, optionally records the string values of specified cells, triggers Workbook.CalculateFormula() to evaluate every formula, saves the updated file as XLSX, and then outputs a before‑and‑after comparison for each requested cell (or sample cells) to confirm that the values have been updated.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // Validate arguments
                // -----------------------------------------------------------------
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: AsposeCellsCalculationDemo <input.xlsx> <output.xlsx> [cellsToVerify]");
                    Console.WriteLine("Example: AsposeCellsCalculationDemo input.xlsx output.xlsx A1,B2");
                    return;
                }

                string inputPath = args[0];
                string outputPath = args[1];
                string[] cellsToVerify = args.Length >= 3 ? args[2].Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries) : new string[0];

                // -----------------------------------------------------------------
                // Load workbook
                // -----------------------------------------------------------------
                Console.WriteLine($"Loading workbook from \"{inputPath}\" ...");
                Workbook workbook = new Workbook(inputPath);

                // -----------------------------------------------------------------
                // Change calculation mode to Automatic
                // -----------------------------------------------------------------
                Console.WriteLine("Setting calculation mode to Automatic...");
                // The CalcModeType enum is part of Aspose.Cells and includes Automatic, Manual, etc.
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;

                // -----------------------------------------------------------------
                // Capture pre‑calculation values (if any cells are requested for verification)
                // -----------------------------------------------------------------
                var preCalcValues = new System.Collections.Generic.Dictionary<string, string>();
                foreach (var cellName in cellsToVerify)
                {
                    try
                    {
                        var cell = workbook.Worksheets[0].Cells[cellName];
                        preCalcValues[cellName] = cell?.StringValue ?? "<null>";
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Warning: Unable to read cell \"{cellName}\" before calculation. {ex.Message}");
                    }
                }

                // -----------------------------------------------------------------
                // Recalculate all formulas
                // -----------------------------------------------------------------
                Console.WriteLine("Recalculating all formulas in the workbook...");
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // Save the workbook after recalculation
                // -----------------------------------------------------------------
                Console.WriteLine($"Saving recalculated workbook to \"{outputPath}\" ...");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                // -----------------------------------------------------------------
                // Verify updated cell values
                // -----------------------------------------------------------------
                if (cellsToVerify.Length > 0)
                {
                    Console.WriteLine("\nVerification of selected cells after recalculation:");
                    foreach (var cellName in cellsToVerify)
                    {
                        try
                        {
                            var cell = workbook.Worksheets[0].Cells[cellName];
                            string postValue = cell?.StringValue ?? "<null>";
                            string preValue = preCalcValues.ContainsKey(cellName) ? preCalcValues[cellName] : "<not captured>";

                            Console.WriteLine($"Cell {cellName}:");
                            Console.WriteLine($"    Before calculation : {preValue}");
                            Console.WriteLine($"    After calculation  : {postValue}");

                            if (preValue != postValue)
                            {
                                Console.WriteLine("    => Value changed as expected.");
                            }
                            else
                            {
                                Console.WriteLine("    => Value did NOT change. Check formula correctness.");
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Error verifying cell \"{cellName}\": {ex.Message}");
                        }
                    }
                }
                else
                {
                    Console.WriteLine("\nNo specific cells were requested for verification. Displaying a few sample cells:");
                    // Show a few generic cells to demonstrate that formulas were evaluated
                    var sampleCells = new[] { "A1", "B2", "C3" };
                    foreach (var cellName in sampleCells)
                    {
                        try
                        {
                            var cell = workbook.Worksheets[0].Cells[cellName];
                            Console.WriteLine($"{cellName}: {cell?.StringValue ?? "<null>"} (Formula: {cell?.Formula ?? "<none>"})");
                        }
                        catch
                        {
                            // ignore missing cells
                        }
                    }
                }

                Console.WriteLine("\nProcess completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
