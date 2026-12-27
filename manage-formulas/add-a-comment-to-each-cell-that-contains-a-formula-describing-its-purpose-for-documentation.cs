using System;
using System.IO;
using Aspose.Cells;

namespace AddFormulaComments
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Usage:
        ///   AddFormulaComments.exe <inputFilePath> [outputFilePath]
        /// If no input file is supplied, a sample workbook with formulas will be created.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                string inputPath = args.Length > 0 ? args[0] : string.Empty;
                string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

                Workbook workbook;

                if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("No valid input file supplied. Creating a sample workbook with formulas.");
                    workbook = CreateSampleWorkbook();
                }

                int worksheetsProcessed = 0;
                int formulaCellsFound = 0;
                int commentsAdded = 0;

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    worksheetsProcessed++;
                    Cells cells = sheet.Cells;

                    // Determine the used range to avoid scanning the entire sheet.
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // A cell contains a formula if its Formula property is not null/empty.
                            if (!string.IsNullOrEmpty(cell.Formula))
                            {
                                formulaCellsFound++;

                                string description = GenerateFormulaDescription(cell.Formula);
                                string commentText = $"Formula: {cell.Formula}\nDescription: {description}";

                                // Add or replace a comment on the cell.
                                // Aspose.Cells stores comments in the worksheet's Comments collection.
                                // Adding a comment with the same cell address replaces the previous one.
                                int commentIndex = sheet.Comments.Add(cell.Name);
                                Comment comment = sheet.Comments[commentIndex];
                                comment.Author = "AutoDoc";
                                comment.Note = commentText;

                                commentsAdded++;
                            }
                        }
                    }
                }

                // Ensure the directory for the output file exists.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete.");
                Console.WriteLine($"Worksheets processed: {worksheetsProcessed}");
                Console.WriteLine($"Formula cells found: {formulaCellsFound}");
                Console.WriteLine($"Comments added/updated: {commentsAdded}");
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Generates a simple human‑readable description for a given Excel formula.
        /// This is a heuristic implementation; for complex formulas it falls back to a generic message.
        /// </summary>
        private static string GenerateFormulaDescription(string formula)
        {
            string upper = formula.ToUpperInvariant();

            if (upper.Contains("SUM"))
                return "Calculates the sum of the specified range.";
            if (upper.Contains("AVERAGE"))
                return "Calculates the average of the specified range.";
            if (upper.Contains("COUNT"))
                return "Counts the number of numeric entries in the specified range.";
            if (upper.Contains("MAX"))
                return "Finds the maximum value in the specified range.";
            if (upper.Contains("MIN"))
                return "Finds the minimum value in the specified range.";
            if (upper.Contains("IF"))
                return "Performs a conditional evaluation.";
            if (upper.Contains("VLOOKUP"))
                return "Looks up a value vertically in a table.";
            if (upper.Contains("HLOOKUP"))
                return "Looks up a value horizontally in a table.";
            if (upper.Contains("CONCATENATE") || upper.Contains("&"))
                return "Concatenates multiple strings or values.";
            // Add more heuristics as needed.

            return "Performs a calculation as defined by the formula.";
        }

        /// <summary>
        /// Creates a sample workbook containing a few formulas for demonstration purposes.
        /// </summary>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some data.
            ws.Cells["A1"].PutValue(10);
            ws.Cells["A2"].PutValue(20);
            ws.Cells["A3"].PutValue(30);
            ws.Cells["B1"].PutValue(5);
            ws.Cells["B2"].PutValue(15);
            ws.Cells["B3"].PutValue(25);

            // Add formulas.
            ws.Cells["C1"].Formula = "=SUM(A1:A3)";
            ws.Cells["C2"].Formula = "=AVERAGE(B1:B3)";
            ws.Cells["C3"].Formula = "=MAX(A1:B3)";
            ws.Cells["C4"].Formula = "=IF(A1>5,\"High\",\"Low\")";

            // Force calculation so that values are stored (optional).
            wb.CalculateFormula();

            return wb;
        }
    }
}