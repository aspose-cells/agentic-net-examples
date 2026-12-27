using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Sample data to import
            string[,] data = new string[,]
            {
                { "A1", "B1", "C1" },
                { "A2", "B2", "C2" },
                { "A3", "B3", "C3" }
            };

            // Merge cells A1:C2 (rows 0‑1, columns 0‑2) to demonstrate merged ranges
            sheet.Cells.Merge(0, 0, 2, 2);

            // Import the array starting at cell D1 (row 0, column 3)
            // ImportArray is available in all Aspose.Cells versions
            sheet.Cells.ImportArray(data, 0, 3);

            // Determine output path and ensure its directory exists
            string outputPath = "Output.xlsx";
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));

            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}