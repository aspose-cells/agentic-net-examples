using System;
using System.IO;
using Aspose.Cells;

namespace HideColumnsExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If a path is supplied as the first argument, use it; otherwise use a default name.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                // Load an existing workbook if the file exists; otherwise create a new one with sample data.
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();

                    // Populate some sample data so the hidden columns are visible in the result.
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "SampleData";

                    // Fill columns A through E with example values.
                    sheet.Cells["A1"].PutValue("Header A");
                    sheet.Cells["B1"].PutValue("Header B");
                    sheet.Cells["C1"].PutValue("Header C (will be hidden)");
                    sheet.Cells["D1"].PutValue("Header D (will be hidden)");
                    sheet.Cells["E1"].PutValue("Header E");

                    for (int row = 2; row <= 10; row++)
                    {
                        sheet.Cells[row - 1, 0].PutValue($"A{row}");
                        sheet.Cells[row - 1, 1].PutValue($"B{row}");
                        sheet.Cells[row - 1, 2].PutValue($"C{row}");
                        sheet.Cells[row - 1, 3].PutValue($"D{row}");
                        sheet.Cells[row - 1, 4].PutValue($"E{row}");
                    }

                    // Save the temporary input file so that the rest of the code works uniformly.
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved as \"{inputPath}\".");
                }

                // Hide columns C and D (zero‑based indices 2 and 3).
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine("Hiding columns C and D...");

                // HideColumn(int columnIndex) hides the column using the default hidden width.
                worksheet.Cells.HideColumn(2); // Column C
                worksheet.Cells.HideColumn(3); // Column D

                // Export (save) the workbook. Hidden columns are preserved automatically.
                Console.WriteLine($"Saving the modified workbook to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}