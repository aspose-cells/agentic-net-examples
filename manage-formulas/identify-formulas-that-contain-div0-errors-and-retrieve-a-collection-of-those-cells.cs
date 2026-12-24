using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace IdentifyDiv0Errors
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// The program loads an Excel workbook, calculates all formulas,
        /// scans every cell in every worksheet and collects cells whose
        /// formula result is the #DIV/0! error.
        /// </summary>
        /// <param name="args">
        /// args[0] – optional path to the input Excel file.
        /// If not supplied, the program will look for "input.xlsx" in the
        /// current directory.
        /// </param>
        static void Main(string[] args)
        {
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Ensure all formulas are evaluated
                workbook.CalculateFormula();

                // Collection that will hold cells with #DIV/0! errors
                List<Cell> divZeroCells = new List<Cell>();

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to avoid scanning the entire sheet
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Skip empty cells early
                            if (cell == null || cell.Type == CellValueType.IsNull)
                                continue;

                            // Check if the cell contains an error value
                            if (cell.Type == CellValueType.IsError)
                            {
                                // The string representation of the error is stored in StringValue
                                // For division‑by‑zero the exact text is "#DIV/0!"
                                if (cell.StringValue.Equals("#DIV/0!", StringComparison.OrdinalIgnoreCase))
                                {
                                    divZeroCells.Add(cell);
                                }
                            }
                        }
                    }
                }

                // Output the results
                Console.WriteLine($"Total cells with #DIV/0! error: {divZeroCells.Count}");
                foreach (Cell errCell in divZeroCells)
                {
                    // The Name property returns the address in A1 style (e.g., "B5")
                    Console.WriteLine($"Worksheet: \"{errCell.Worksheet.Name}\", Cell: {errCell.Name}, Formula: {errCell.Formula}");
                }

                // Optionally, you could save the workbook with a note or highlight the error cells.
                // For demonstration, we will highlight them with a light red background.
                foreach (Cell errCell in divZeroCells)
                {
                    Style style = errCell.GetStyle();
                    style.ForegroundColor = System.Drawing.Color.LightCoral;
                    style.Pattern = BackgroundType.Solid;
                    errCell.SetStyle(style);
                }

                // Save the modified workbook
                string outputPath = System.IO.Path.Combine(
                    System.IO.Path.GetDirectoryName(inputPath) ?? "",
                    System.IO.Path.GetFileNameWithoutExtension(inputPath) + "_Div0Highlighted.xlsx");

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with highlighted errors to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}