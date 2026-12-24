using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace OffsetRangeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate some sample data in the source area A1:B3
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(2.5);
                cells["A3"].PutValue("Orange");
                cells["B3"].PutValue(1.8);

                // Create a source range covering A1:B3
                AsposeRange sourceRange = cells.CreateRange("A1:B3");

                // Offset the range by zero rows and zero columns to obtain a duplicate reference
                // Use GetOffset since Range does not have an Offset method
                AsposeRange duplicateRange = sourceRange.GetOffset(0, 0);

                // Create a target range where the duplicated data will be placed (C1:D3)
                AsposeRange targetRange = cells.CreateRange("C1:D3");

                // Copy the duplicate range to the target range
                duplicateRange.Copy(targetRange);

                // Determine output path and ensure the directory exists
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "OffsetRangeDemo.xlsx");
                string? outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook to disk
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Source range: " + sourceRange.RefersTo);
                Console.WriteLine("Duplicate range (offset 0,0): " + duplicateRange.RefersTo);
                Console.WriteLine("Data copied to target range C1:D3.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}