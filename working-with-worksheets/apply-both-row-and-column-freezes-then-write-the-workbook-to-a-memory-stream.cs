using System;
using System.IO;
using Aspose.Cells;

namespace FreezePanesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data
                for (int row = 0; row < 20; row++)
                {
                    for (int col = 0; col < 10; col++)
                    {
                        worksheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Freeze the first 3 rows and first 2 columns.
                // The cell D4 (row 4, column 3) will be the top‑left visible cell after the freeze.
                worksheet.FreezePanes("D4", 3, 2);

                // Write the workbook to a memory stream in XLSX format
                using (MemoryStream memoryStream = new MemoryStream())
                {
                    workbook.Save(memoryStream, SaveFormat.Xlsx);

                    Console.WriteLine($"Workbook saved to memory stream. Length = {memoryStream.Length} bytes.");

                    // Reset position if the stream will be read later
                    memoryStream.Position = 0;

                    // Demonstrate writing the stream to a file
                    string outputPath = Path.Combine(Environment.CurrentDirectory, "FrozenWorkbook.xlsx");
                    File.WriteAllBytes(outputPath, memoryStream.ToArray());
                    Console.WriteLine($"Workbook also written to file: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}