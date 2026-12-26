using System;
using System.IO;
using Aspose.Cells;

namespace FreezePanesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : null;
            string outputPath = "FrozenPanesDemo.xlsx";

            Workbook workbook = null;

            try
            {
                if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
                {
                    // Load existing workbook
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    // Create a new workbook when no valid input file is provided
                    Console.WriteLine("No valid input file supplied. Creating a new workbook.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // Populate some sample data to illustrate the frozen headers
                    ws.Cells["A1"].PutValue("Header Row");
                    ws.Cells["B1"].PutValue("Header Column");
                    for (int row = 2; row <= 20; row++)
                    {
                        ws.Cells[row - 1, 0].PutValue($"Row {row - 1}");
                        ws.Cells[row - 1, 1].PutValue($"Data {row - 1}");
                    }
                }

                // Access the first worksheet (or the active one if loaded)
                Worksheet worksheet = workbook.Worksheets[0];

                // Freeze panes so that the first row and first column stay visible.
                // Parameters: row index, column index, number of frozen rows, number of frozen columns.
                // Row and column indices are zero‑based. To freeze the top row and left column,
                // we set the freeze point at cell B2 (row=1, column=1) and freeze 1 row and 1 column.
                Console.WriteLine("Applying FreezePanes to keep first row and column visible...");
                worksheet.FreezePanes(1, 1, 1, 1);

                // Save the workbook
                Console.WriteLine($"Saving workbook to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Dispose the workbook if it implements IDisposable
                if (workbook is IDisposable disposableWorkbook)
                {
                    disposableWorkbook.Dispose();
                }
            }
        }
    }
}