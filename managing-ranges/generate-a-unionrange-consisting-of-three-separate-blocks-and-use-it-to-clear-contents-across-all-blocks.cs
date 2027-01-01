// Title: How to create a UnionRange of three non‑contiguous blocks and clear their contents with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# clear values in multiple non‑contiguous ranges | Create UnionRange from comma‑separated addresses in Aspose.Cells .NET | Iterate over UnionRange cells to remove data using Aspose.Cells | Example of clearing A1:A3, C1:C3, and E1:E3 with UnionRange in C# | Save workbook after clearing UnionRange cells in Aspose.Cells
// Tags: UnionRange creation from comma‑separated addresses Aspose.Cells | clearing values in non‑contiguous ranges with UnionRange | iterating UnionRange cells to set empty string Aspose.Cells | saving workbook after UnionRange clear operation .NET | C# example for UnionRange clear contents Aspose.Cells

using System;
using Aspose.Cells;

namespace UnionRangeClearDemo
{
    // The sample program creates a new Workbook, populates three separate blocks (A1:A3, C1:C3, E1:E3) with data, builds a UnionRange using the address string "A1:A3,C1:C3,E1:E3", iterates through each Cell in the UnionRange to set an empty string (clearing the contents), and then saves the workbook as UnionRangeClearDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate three separate blocks with sample data
                // Block 1: A1:A3
                worksheet.Cells["A1"].PutValue("Block1-Row1");
                worksheet.Cells["A2"].PutValue("Block1-Row2");
                worksheet.Cells["A3"].PutValue("Block1-Row3");

                // Block 2: C1:C3
                worksheet.Cells["C1"].PutValue("Block2-Row1");
                worksheet.Cells["C2"].PutValue("Block2-Row2");
                worksheet.Cells["C3"].PutValue("Block2-Row3");

                // Block 3: E1:E3
                worksheet.Cells["E1"].PutValue("Block3-Row1");
                worksheet.Cells["E2"].PutValue("Block3-Row2");
                worksheet.Cells["E3"].PutValue("Block3-Row3");

                // Create a UnionRange that consists of the three blocks
                // The address string uses commas to separate distinct ranges
                UnionRange unionRange = workbook.Worksheets.CreateUnionRange("A1:A3,C1:C3,E1:E3", 0);

                Console.WriteLine($"UnionRange created. RefersTo: {unionRange.RefersTo}");
                Console.WriteLine($"Number of cells in UnionRange: {unionRange.CellCount}");

                // Clear contents of all cells in the union range
                // UnionRange implements IEnumerable, so we can iterate over its cells
                foreach (Cell cell in unionRange)
                {
                    // Setting an empty string removes the existing value
                    cell.PutValue(string.Empty);
                }

                Console.WriteLine("All cells in the UnionRange have been cleared.");

                // Save the workbook to verify the result
                string outputPath = "UnionRangeClearDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
