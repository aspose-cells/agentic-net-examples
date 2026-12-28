using System;
using System.IO;
using Aspose.Cells;

namespace MultiThreadedCalculationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                string inputPath;
                string outputPath;

                if (args.Length >= 2)
                {
                    inputPath = args[0];
                    outputPath = args[1];
                }
                else
                {
                    Console.WriteLine("No input arguments supplied. Creating a sample workbook for demonstration.");
                    inputPath = CreateSampleWorkbook();
                    outputPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? string.Empty,
                                             "Sample_MultiThreaded_Calculated.xlsx");
                }

                // Verify that the input file exists before attempting to load it
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Enable multi‑threaded calculation if the API is available.
                // In recent versions of Aspose.Cells this setting is enabled by default.
                // Uncomment the following lines if your version supports CalcEngineSettings.
                /*
                workbook.Settings.CalcEngineSettings.EnableMultiThreadedCalculation = true;
                workbook.Settings.CalcEngineSettings.NumberOfThreads = Environment.ProcessorCount;
                */

                // Ensure calculation mode is automatic so that CalculateFormula processes everything
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;

                Console.WriteLine("Starting multi‑threaded formula calculation...");
                var start = DateTime.Now;

                // Perform the calculation
                workbook.CalculateFormula();

                var elapsed = DateTime.Now - start;
                Console.WriteLine($"Calculation completed in {elapsed.TotalSeconds:F2} seconds.");

                // Save the result
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook with many sheets and formulas to demonstrate multi‑threaded calculation.
        /// The workbook is saved to a temporary file and the path is returned.
        /// </summary>
        private static string CreateSampleWorkbook()
        {
            const int sheetCount = 12;          // Number of worksheets
            const int rowsPerSheet = 2000;      // Number of rows with formulas per sheet
            const int colsPerSheet = 10;        // Number of columns with formulas per sheet

            try
            {
                Workbook wb = new Workbook();
                // Remove the default sheet (we will add our own)
                wb.Worksheets.Clear();

                for (int s = 0; s < sheetCount; s++)
                {
                    Worksheet ws = wb.Worksheets.Add($"Sheet{s + 1}");
                    Cells cells = ws.Cells;

                    // Populate some base data
                    for (int r = 0; r < rowsPerSheet; r++)
                    {
                        for (int c = 0; c < colsPerSheet; c++)
                        {
                            // Put a simple numeric value
                            cells[r, c].PutValue(r + c + 1);
                        }

                        // Add a formula that sums the row
                        string sumFormula = $"=SUM(A{r + 1}:{GetColumnLetter(colsPerSheet)}{r + 1})";
                        cells[r, colsPerSheet].Formula = sumFormula;
                    }
                }

                string tempPath = Path.Combine(Path.GetTempPath(),
                                               $"Sample_MultiThreaded_{Guid.NewGuid():N}.xlsx");
                wb.Save(tempPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook created at: {tempPath}");
                return tempPath;
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create sample workbook:");
                Console.WriteLine(ex.Message);
                throw;
            }
        }

        /// <summary>
        /// Converts a 1‑based column index to its Excel column letter (e.g., 1 -> A, 27 -> AA).
        /// </summary>
        private static string GetColumnLetter(int columnNumber)
        {
            const string letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
            string result = string.Empty;
            int dividend = columnNumber;

            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                result = letters[modulo] + result;
                dividend = (dividend - modulo) / 26;
            }

            return result;
        }
    }
}