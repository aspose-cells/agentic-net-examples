using System;
using System.IO;
using Aspose.Cells;

namespace FreezePanesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // If an input file exists, load it; otherwise create a new workbook with sample data
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();

                    // Populate some sample data for demonstration
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Data";

                    // Header row (first row)
                    ws.Cells["A1"].PutValue("ID");
                    ws.Cells["B1"].PutValue("Name");
                    ws.Cells["C1"].PutValue("Score");
                    ws.Cells["D1"].PutValue("Remarks");

                    // Sample rows
                    for (int i = 2; i <= 20; i++)
                    {
                        ws.Cells[i - 1, 0].PutValue(i - 1);                     // ID
                        ws.Cells[i - 1, 1].PutValue($"Item {i - 1}");          // Name
                        ws.Cells[i - 1, 2].PutValue((i - 1) * 5);              // Score
                        ws.Cells[i - 1, 3].PutValue("N/A");                    // Remarks
                    }
                }

                // Access the first worksheet (or the one we just created)
                Worksheet worksheet = workbook.Worksheets[0];

                // Freeze the top row and the first two columns.
                // The split occurs at cell C2 (row index 1, column index 2).
                // Freeze 1 row (the top row) and 2 columns (A and B).
                Console.WriteLine("Applying FreezePanes to keep the top row and first two columns visible...");
                worksheet.FreezePanes("C2", 1, 2);
                // Alternative overload:
                // worksheet.FreezePanes(1, 2, 1, 2);

                // Save the modified workbook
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
                if (workbook is IDisposable disposable)
                {
                    disposable.Dispose();
                }
            }
        }
    }
}