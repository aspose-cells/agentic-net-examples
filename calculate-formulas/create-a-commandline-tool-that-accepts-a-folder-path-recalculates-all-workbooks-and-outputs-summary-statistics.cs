using System;
using System.IO;
using System.Diagnostics;
using Aspose.Cells;

namespace RecalculateWorkbooks
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: RecalculateWorkbooks <folderPath>");
                return;
            }

            string folderPath = args[0];

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: Folder \"{folderPath}\" does not exist.");
                return;
            }

            // Supported Excel extensions
            string[] extensions = new[] { "*.xls", "*.xlsx", "*.xlsm", "*.xlsb" };
            var files = new System.Collections.Generic.List<string>();

            foreach (var ext in extensions)
            {
                files.AddRange(Directory.GetFiles(folderPath, ext, SearchOption.AllDirectories));
            }

            if (files.Count == 0)
            {
                Console.WriteLine("No Excel workbooks found in the specified folder.");
                return;
            }

            int totalWorkbooks = 0;
            int totalWorksheets = 0;
            long totalFormulas = 0;
            Stopwatch sw = Stopwatch.StartNew();

            foreach (var filePath in files)
            {
                try
                {
                    // Load workbook
                    Workbook workbook = new Workbook(filePath);

                    // Count worksheets
                    totalWorksheets += workbook.Worksheets.Count;

                    // Count formulas before recalculation
                    long workbookFormulaCount = 0;
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        // Iterate through all cells in the used range
                        var cells = sheet.Cells;
                        var maxRow = cells.MaxDataRow;
                        var maxCol = cells.MaxDataColumn;

                        for (int row = 0; row <= maxRow; row++)
                        {
                            for (int col = 0; col <= maxCol; col++)
                            {
                                var cell = cells[row, col];
                                if (cell != null && cell.IsFormula)
                                {
                                    workbookFormulaCount++;
                                }
                            }
                        }
                    }
                    totalFormulas += workbookFormulaCount;

                    // Recalculate all formulas
                    workbook.CalculateFormula();

                    // Save the workbook (overwrite original file)
                    workbook.Save(filePath);

                    totalWorkbooks++;
                    Console.WriteLine($"Processed: {Path.GetFileName(filePath)} (Formulas: {workbookFormulaCount})");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process \"{filePath}\": {ex.Message}");
                }
            }

            sw.Stop();

            // Output summary statistics
            Console.WriteLine();
            Console.WriteLine("=== Summary ===");
            Console.WriteLine($"Total workbooks processed : {totalWorkbooks}");
            Console.WriteLine($"Total worksheets           : {totalWorksheets}");
            Console.WriteLine($"Total formulas found       : {totalFormulas}");
            Console.WriteLine($"Elapsed time               : {sw.Elapsed}");
        }
    }
}