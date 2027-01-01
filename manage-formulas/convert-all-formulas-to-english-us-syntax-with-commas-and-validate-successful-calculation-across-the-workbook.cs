// Title: Convert all workbook formulas to English (US) comma syntax and validate calculations with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# replace semicolon separators in formulas with commas | How to recalculate an Excel workbook after changing formula language using Aspose.Cells | Detect cells with formula errors after converting to US English syntax in .NET | Batch convert formulas to English US format in an Excel file with Aspose.Cells | Validate formula calculations after bulk formula conversion in C#
// Tags: convert workbook formulas to English US syntax Aspose.Cells | bulk update formula delimiters to commas Aspose.Cells | recalculate entire workbook after formula syntax change Aspose.Cells | collect cells with formula errors post conversion .NET | set formula with parsing options using Aspose.Cells API

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FormulaConversionDemo
{
    // Loads an Excel workbook, iterates through each worksheet to replace semicolon argument separators with commas (English US syntax), reassigns the modified formulas using SetFormula with parsing enabled, recalculates the entire workbook, gathers any cells that still return errors, and saves the converted workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: FormulaConversionDemo <inputWorkbookPath> [outputWorkbookPath]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            string outputPath = args.Length > 1 ? args[1] : Path.Combine(
                Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory,
                Path.GetFileNameWithoutExtension(inputPath) + "_Converted.xlsx");

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Convert all formulas to English (US) syntax with commas
                ConvertAllFormulasToEnglishUS(workbook);

                // Recalculate the workbook after conversion
                workbook.CalculateFormula();

                // Validate that all formulas calculated without errors
                List<string> errorCells = ValidateFormulaCalculations(workbook);

                if (errorCells.Count == 0)
                {
                    Console.WriteLine("All formulas converted and calculated successfully.");
                }
                else
                {
                    Console.WriteLine("The following formula cells resulted in errors after conversion:");
                    foreach (var cellRef in errorCells)
                    {
                        Console.WriteLine($" - {cellRef}");
                    }
                }

                // Save the converted workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Converted workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="workbook">The workbook whose formulas will be converted.</param>
        private static void ConvertAllFormulasToEnglishUS(Workbook workbook)
        {
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                // Use the maximum used row/column to limit iteration
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell.IsFormula)
                        {
                            string originalFormula = cell.Formula;

                            // Replace semicolon argument separators with commas
                            // Also trim any surrounding whitespace
                            string convertedFormula = originalFormula.Replace(";", ",").Trim();

                            // Only set the formula again if it changed
                            if (!string.Equals(originalFormula, convertedFormula, StringComparison.Ordinal))
                            {
                                // Use SetFormula with parsing enabled to ensure the new formula is valid
                                cell.SetFormula(convertedFormula, new FormulaParseOptions() { Parse = true }, null);
                            }
                        }
                    }
                }
            }
        }

        /// <summary>
        /// After calculation, checks each formula cell for error values.
        /// Returns a list of cell references (e.g., "Sheet1!B2") that contain errors.
        /// </summary>
        /// <param name="workbook">The workbook to validate.</param>
        /// <returns>List of cell references with calculation errors.</returns>
        private static List<string> ValidateFormulaCalculations(Workbook workbook)
        {
            List<string> errorCells = new List<string>();

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell.IsFormula)
                        {
                            // If the cell type is an error, record it
                            if (cell.Type == CellValueType.IsError)
                            {
                                string cellRef = $"{sheet.Name}!{cell.Name}";
                                errorCells.Add(cellRef);
                            }
                        }
                    }
                }
            }

            return errorCells;
        }
    }
}
