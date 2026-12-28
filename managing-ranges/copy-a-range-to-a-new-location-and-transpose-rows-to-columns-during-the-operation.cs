using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Path to the source workbook
            string inputPath = "input.xlsx";

            // Load existing workbook or create a sample one if it does not exist
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];

                // Populate sample data in A1:C3
                ws.Cells["A1"].PutValue("Item");
                ws.Cells["B1"].PutValue("Qty");
                ws.Cells["C1"].PutValue("Price");
                ws.Cells["A2"].PutValue("Apple");
                ws.Cells["B2"].PutValue(10);
                ws.Cells["C2"].PutValue(1.5);
                ws.Cells["A3"].PutValue("Banana");
                ws.Cells["B3"].PutValue(20);
                ws.Cells["C3"].PutValue(0.8);

                workbook.Save(inputPath, SaveFormat.Xlsx);
            }

            // Get the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the source range to copy (e.g., "A1:C3")
            Aspose.Cells.Range sourceRange = worksheet.Cells.CreateRange("A1:C3");

            // Define the top‑left cell of the destination range (e.g., "E1")
            Aspose.Cells.Range destinationRange = worksheet.Cells.CreateRange("E1");

            // Copy the source range to the destination
            sourceRange.Copy(destinationRange);

            // Transpose the copied range (rotate rows to columns)
            destinationRange.Transpose();

            // Save the modified workbook
            string outputPath = "output.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Range successfully transposed and saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}