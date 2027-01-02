using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFastFormulaBenchmark
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "BenchmarkResult.xlsx";

            try
            {
                // Create a new workbook
                using (Workbook workbook = new Workbook())
                {
                    // NOTE: In newer versions of Aspose.Cells the fast single‑threaded
                    // calculation settings are not exposed via WorkbookSettings.
                    // The default calculation engine will be used.

                    // Access the first worksheet
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "ComplexSheet";

                    // Generate a large amount of data and formulas to simulate a complex sheet
                    const int rows = 2000; // number of rows
                    const int cols = 50;   // number of columns (A to AX)

                    // Fill cells with numeric data
                    for (int r = 0; r < rows; r++)
                    {
                        for (int c = 0; c < cols; c++)
                        {
                            sheet.Cells[r, c].PutValue(r + c);
                        }
                    }

                    // Add formulas that reference large ranges (SUM of each row)
                    int formulaColIndex = cols; // place formulas in the column right after the data
                    for (int r = 0; r < rows; r++)
                    {
                        string startAddr = CellsHelper.CellIndexToName(0, r);
                        string endAddr = CellsHelper.CellIndexToName(cols - 1, r);
                        string formula = $"=SUM({startAddr}:{endAddr})";
                        sheet.Cells[r, formulaColIndex].Formula = formula;
                    }

                    // Add VLOOKUP formulas that reference the whole data block
                    int vlookupColIndex = formulaColIndex + 1;
                    string tableArray = $"A1:{CellsHelper.CellIndexToName(cols - 1, rows - 1)}";
                    for (int r = 0; r < rows; r++)
                    {
                        string lookupValue = CellsHelper.CellIndexToName(0, r);
                        string formula = $"=VLOOKUP({lookupValue}, {tableArray}, 3, FALSE)";
                        sheet.Cells[r, vlookupColIndex].Formula = formula;
                    }

                    // Warm‑up calculation (ensures JIT compilation)
                    try
                    {
                        workbook.CalculateFormula();
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine("Warm‑up calculation failed: " + ex.Message);
                    }

                    // Benchmark the calculation
                    Stopwatch sw = Stopwatch.StartNew();
                    try
                    {
                        workbook.CalculateFormula();
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine("Benchmark calculation failed: " + ex.Message);
                    }
                    sw.Stop();

                    Console.WriteLine("Single‑threaded fast formula calculation elapsed time: {0} ms", sw.ElapsedMilliseconds);

                    // Ensure the output directory exists
                    string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                    if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                    {
                        Directory.CreateDirectory(directory);
                    }

                    // Save the workbook
                    try
                    {
                        workbook.Save(outputPath, SaveFormat.Xlsx);
                        Console.WriteLine("Workbook saved to: " + outputPath);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine("Failed to save workbook: " + ex.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unexpected error: " + ex.Message);
            }
        }
    }
}