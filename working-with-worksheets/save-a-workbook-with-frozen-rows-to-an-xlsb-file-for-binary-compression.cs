using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsXlsbFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define output file path (saved in the same folder as the executable)
            string outputFile = Path.Combine(Directory.GetCurrentDirectory(), "FrozenRowsWorkbook.xlsb");

            // Ensure any existing file is removed to avoid confusion
            if (File.Exists(outputFile))
            {
                try
                {
                    File.Delete(outputFile);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to delete existing file '{outputFile}': {ex.Message}");
                    return;
                }
            }

            try
            {
                // Create a new workbook
                using (Workbook workbook = new Workbook())
                {
                    // Access the first worksheet
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Data";

                    // Populate some sample data
                    Cells cells = sheet.Cells;
                    cells["A1"].PutValue("ID");
                    cells["B1"].PutValue("Name");
                    cells["C1"].PutValue("Score");

                    for (int i = 2; i <= 20; i++)
                    {
                        cells[$"A{i}"].PutValue(i - 1);
                        cells[$"B{i}"].PutValue($"Student {i - 1}");
                        cells[$"C{i}"].PutValue(50 + (i % 50));
                    }

                    // Freeze the first row (header) so it stays visible while scrolling
                    // Parameters: row, column, freezedRows, freezedColumns
                    sheet.FreezePanes(1, 0, 1, 0);

                    // Configure Xlsb save options with binary compression
                    XlsbSaveOptions saveOptions = new XlsbSaveOptions
                    {
                        CompressionType = OoxmlCompressionType.Level6,
                        ExportAllColumnIndexes = true,
                        ClearData = false
                    };

                    // Save the workbook as an XLSB file using the specified options
                    workbook.Save(outputFile, saveOptions);
                    Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook: {ex.Message}");
            }
        }
    }
}