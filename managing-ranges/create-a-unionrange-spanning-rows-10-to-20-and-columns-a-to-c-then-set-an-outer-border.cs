using System;
using Aspose.Cells;
using System.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Define a union range that spans columns A to C and rows 10 to 20
            // Address format: "A10:C20"
            UnionRange unionRange = workbook.Worksheets.CreateUnionRange("A10:C20", 0);

            // Apply an outer (outline) border to the union range
            // Using a thin black line for all four sides
            unionRange.SetOutlineBorders(CellBorderType.Thin, Color.Black);

            // (Optional) Put a sample value into the range to visualize it
            unionRange.PutValue("Union Range", false, false);

            // Save the workbook to a file
            string outputPath = "UnionRangeWithBorder.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}