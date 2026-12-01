// Title: How to create a UnionRange for A10:C20 and add a medium black outer border using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# create UnionRange for cells A10 to C20 | Set outline border on a UnionRange in Aspose.Cells .NET | Apply medium black border to a range programmatically with Aspose.Cells | Save workbook after formatting a UnionRange in C# | Create and style a multi‑row multi‑column UnionRange using Aspose.Cells API
// Tags: unionrange creation Aspose.Cells C# | apply medium border Aspose.Cells | format range A10:C20 Aspose.Cells | set outer border UnionRange | save workbook with styled range Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a new Workbook, defines a UnionRange covering cells A10:C20 on the first worksheet, applies a medium black outer border to that range, assigns a text value for visibility, and saves the file as 'UnionRangeWithBorder.xlsx'.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the address that covers rows 10‑20 and columns A‑C
            // Excel rows are 1‑based, so "A10:C20" is correct
            string rangeAddress = "A10:C20";

            // Create a UnionRange for the specified address on the first sheet (index 0)
            UnionRange unionRange = workbook.Worksheets.CreateUnionRange(rangeAddress, 0);

            // Set an outer border around the union range.
            // Choose a border style (e.g., Medium) and a color (e.g., Black)
            unionRange.SetOutlineBorders(CellBorderType.Medium, Color.Black);

            // (Optional) Put a value into the whole range so the border is visible in the file
            unionRange.Value = "UnionRange";

            // Save the workbook to disk
            string outputPath = "UnionRangeWithBorder.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
