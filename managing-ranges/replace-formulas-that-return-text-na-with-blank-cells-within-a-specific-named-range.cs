using System;
using System.IO;
using Aspose.Cells;

namespace ReplaceNAWithBlank
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: ReplaceNAWithBlank <input.xlsx> <NamedRange> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string rangeName = args[1];
            string outputPath = args[2];

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Ensure the workbook has at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any worksheets.");
                    return;
                }

                // Find the named range (global or sheet‑level) in the workbook
                Name namedRange = workbook.Worksheets.Names[rangeName];
                if (namedRange == null)
                {
                    Console.WriteLine($"Named range \"{rangeName}\" was not found in the workbook.");
                    return;
                }

                // Get the actual cell range that the name refers to
                Aspose.Cells.Range targetRange = namedRange.GetRange();

                // Recalculate all formulas so that cell values are up‑to‑date
                workbook.CalculateFormula();

                // Iterate through each cell in the range
                for (int r = 0; r < targetRange.RowCount; r++)
                {
                    for (int c = 0; c < targetRange.ColumnCount; c++)
                    {
                        Cell cell = targetRange[r, c];

                        // Replace any cell (formula result or literal) that equals "N/A" with a blank
                        if (cell.Type == CellValueType.IsString && cell.StringValue == "N/A")
                        {
                            cell.PutValue(string.Empty);
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Processing complete. Output saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}