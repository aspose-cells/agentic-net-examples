using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsTextToColumnsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate column A with space‑delimited text
                cells["A1"].PutValue("John Doe 30");
                cells["A2"].PutValue("Jane Smith 25");
                cells["A3"].PutValue("Bob Brown 40");

                // Split the text in column A into separate columns (FirstName, LastName, Age)
                for (int row = 0; row < 3; row++)
                {
                    string source = cells[row, 0].StringValue; // column A
                    if (!string.IsNullOrEmpty(source))
                    {
                        string[] parts = source.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
                        for (int col = 0; col < parts.Length && col < 3; col++)
                        {
                            cells[row, col].PutValue(parts[col]);
                        }
                    }
                }

                // Define output file path
                string outputPath = "SplitColumnsOutput.xlsx";

                // Ensure the directory exists to avoid FileNotFoundException
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the result to an XLSX file
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Text successfully split and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}