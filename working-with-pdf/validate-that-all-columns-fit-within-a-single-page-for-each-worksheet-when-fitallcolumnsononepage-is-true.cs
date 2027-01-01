using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ValidateColumnsFitOnOnePage
{
    class Program
    {
        static void Main(string[] args)
        {
            Workbook workbook = null;

            // ------------------------------------------------------------
            // Determine source workbook: either from argument or a generated sample.
            // ------------------------------------------------------------
            if (args.Length > 0 && File.Exists(args[0]))
            {
                try
                {
                    workbook = new Workbook(args[0]);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error loading workbook: {ex.Message}");
                    Environment.Exit(1);
                }
            }
            else
            {
                // No valid input file supplied – create a sample workbook in memory.
                Console.WriteLine("No valid input file provided. Creating a sample workbook for validation.");
                workbook = CreateSampleWorkbook();
            }

            // ------------------------------------------------------------
            // Configure print options to force all columns onto one page per sheet.
            // ------------------------------------------------------------
            ImageOrPrintOptions printOptions = new ImageOrPrintOptions
            {
                AllColumnsInOnePagePerSheet = true,
                OnePagePerSheet = true
            };

            bool overallSuccess = true;

            // ------------------------------------------------------------
            // Iterate through each worksheet and validate column fitting.
            // ------------------------------------------------------------
            for (int wsIndex = 0; wsIndex < workbook.Worksheets.Count; wsIndex++)
            {
                Worksheet worksheet = workbook.Worksheets[wsIndex];
                string sheetName = worksheet.Name;

                try
                {
                    // Retrieve automatically calculated page areas based on the print options.
                    CellArea[] pageAreas = worksheet.GetPrintingPageBreaks(printOptions);

                    if (pageAreas == null || pageAreas.Length == 0)
                    {
                        Console.WriteLine($"[Sheet: {sheetName}] No page areas were generated. Validation cannot be performed.");
                        overallSuccess = false;
                        continue;
                    }

                    // The first page area defines the expected column range when AllColumnsInOnePagePerSheet is true.
                    int expectedStartColumn = pageAreas[0].StartColumn;
                    int expectedEndColumn   = pageAreas[0].EndColumn;

                    bool columnsFitInOnePage = true;

                    // Verify that every page area uses the same column range.
                    foreach (CellArea area in pageAreas)
                    {
                        if (area.StartColumn != expectedStartColumn || area.EndColumn != expectedEndColumn)
                        {
                            columnsFitInOnePage = false;
                            break;
                        }
                    }

                    if (columnsFitInOnePage)
                    {
                        Console.WriteLine($"[Sheet: {sheetName}] SUCCESS – All columns fit within a single page (Columns {expectedStartColumn}-{expectedEndColumn}).");
                    }
                    else
                    {
                        Console.WriteLine($"[Sheet: {sheetName}] FAILURE – Columns span multiple pages.");
                        overallSuccess = false;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[Sheet: {sheetName}] Error during validation: {ex.Message}");
                    overallSuccess = false;
                }
            }

            // ------------------------------------------------------------
            // Final result.
            // ------------------------------------------------------------
            if (overallSuccess)
            {
                Console.WriteLine("Validation completed successfully: every worksheet conforms to AllColumnsInOnePagePerSheet.");
                Environment.Exit(0);
            }
            else
            {
                Console.WriteLine("Validation completed with errors: one or more worksheets have columns that exceed a single page.");
                Environment.Exit(1);
            }
        }

        /// <summary>
        /// Creates a simple workbook with sample data for demonstration purposes.
        /// </summary>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "SampleSheet";

            // Populate a few rows and columns.
            for (int row = 0; row < 20; row++)
            {
                for (int col = 0; col < 10; col++)
                {
                    ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            return wb;
        }
    }
}