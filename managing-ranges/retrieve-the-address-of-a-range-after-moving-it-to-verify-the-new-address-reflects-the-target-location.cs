// Title: How to retrieve the new address of a range after using MoveTo in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# get range address after MoveTo | C# Aspose.Cells retrieve updated range location after moving cells | How to verify new range address when moving a range with Aspose.Cells | Get address of moved range in Aspose.Cells .NET example | Aspose.Cells MoveTo method returns new range address
// Tags: Aspose.Cells MoveTo range address | C# retrieve moved range location | Aspose.Cells range address after move | Aspose.Cells workbook save after moving range | Aspose.Cells range manipulation example

using System;
using Aspose.Cells;

// The example creates a workbook, defines a source range A1:B2, displays its original address, moves the range to D4 using MoveTo(3,3), prints the updated address, reads a value from the moved top‑left cell, and saves the workbook as MovedRangeDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Create a source range A1:B2 with sample data
            Aspose.Cells.Range sourceRange = cells.CreateRange("A1:B2");
            sourceRange[0, 0].PutValue("Item");
            sourceRange[0, 1].PutValue("Price");
            sourceRange[1, 0].PutValue("Apple");
            sourceRange[1, 1].PutValue(2.5);

            // Display the original address of the source range
            Console.WriteLine("Original range address: " + sourceRange.Address);

            // Move the range to a new location.
            // MoveTo(row, column) uses zero‑based indices.
            // Moving to row 3, column 3 places the top‑left cell at D4.
            sourceRange.MoveTo(3, 3);

            // After moving, the same Range object reflects the new location.
            Console.WriteLine("New range address after move: " + sourceRange.Address);

            // Verify by reading a value from the moved location
            Console.WriteLine("Value at new top‑left cell (" + sourceRange[0, 0].Name + "): " +
                              sourceRange[0, 0].StringValue);

            // Save the workbook so you can open it and see the moved cells
            string outputPath = "MovedRangeDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine("Workbook saved to: " + outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
