// Title: Replace named range references in all formulas from "OldRange" to "NewRange" using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# replace OldRange with NewRange in workbook formulas | how to rename a named range in Excel formulas programmatically with Aspose.Cells | bulk update formula references across all worksheets using Aspose.Cells .NET | C# code to change named range references in Excel file with Aspose.Cells | iterate through cells and modify formulas containing specific range name Aspose.Cells
// Tags: named range formula replacement Aspose.Cells | bulk formula update .NET | iterate worksheets modify formulas C# | rename Excel named range programmatically | search replace formula text Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ReplaceFormulaReferences
{
    // The example loads an XLSX workbook with Aspose.Cells, walks through every worksheet and each used cell, detects formulas that contain the named range "OldRange", replaces that token with "NewRange", writes the updated formula back, and saves the modified workbook to the specified output file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Default file names in the executable directory
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                inputPath = Path.Combine(exeDir, "input.xlsx");
                outputPath = Path.Combine(exeDir, "output.xlsx");
                Console.WriteLine("Usage: ReplaceFormulaReferences <input.xlsx> <output.xlsx>");
                Console.WriteLine($"No arguments supplied. Falling back to default files:");
                Console.WriteLine($"  Input : {inputPath}");
                Console.WriteLine($"  Output: {outputPath}");
            }

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Get the cells collection for the current sheet
                    Cells cells = sheet.Cells;

                    // Iterate through all used cells
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Process only cells that contain a formula
                            if (cell != null && cell.IsFormula)
                            {
                                string formula = cell.Formula;

                                // Check if the formula references the old range name
                                if (!string.IsNullOrEmpty(formula) && formula.Contains("OldRange"))
                                {
                                    // Replace the old range name with the new one
                                    string updatedFormula = formula.Replace("OldRange", "NewRange");

                                    // Assign the updated formula back to the cell
                                    cell.Formula = updatedFormula;

                                    Console.WriteLine($"Updated formula in sheet '{sheet.Name}' cell {cell.Name}");
                                }
                            }
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
