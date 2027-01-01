using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace DeleteNonContiguousRanges
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data
                worksheet.Cells["A1"].PutValue("Item 1");
                worksheet.Cells["A2"].PutValue("Item 2");
                worksheet.Cells["A3"].PutValue("Item 3");
                worksheet.Cells["C1"].PutValue("Data 1");
                worksheet.Cells["C2"].PutValue("Data 2");
                worksheet.Cells["C3"].PutValue("Data 3");
                worksheet.Cells["E1"].PutValue("Keep Me");

                // Create a union range consisting of two non‑contiguous blocks: A1:A3 and C1:C3
                UnionRange unionRange = workbook.Worksheets.CreateUnionRange("A1:A3,C1:C3", 0);

                // Output union range information
                Console.WriteLine($"Union range created. RefersTo = {unionRange.RefersTo}");
                Console.WriteLine($"Number of sub‑ranges in the union: {unionRange.RangeCount}");

                // Clear each sub‑range within the union
                foreach (AsposeRange subRange in unionRange.Ranges)
                {
                    subRange.Clear();
                    Console.WriteLine($"Cleared sub‑range: {subRange.RefersTo}");
                }

                // Save the workbook
                string outputPath = "DeletedNonContiguousRanges.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}