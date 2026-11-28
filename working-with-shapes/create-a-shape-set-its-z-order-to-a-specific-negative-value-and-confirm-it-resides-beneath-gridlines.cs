// Title: Add a rectangle shape and send it behind gridlines by using a negative Z‑order with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# move shape behind gridlines using negative ZOrder | How to set a shape's ZOrderPosition to a negative value in Aspose.Cells .NET | Send a rectangle shape to back of worksheet layers with ToFrontOrBack method | Verify shape is behind gridlines after changing Z-order in an Excel file using Aspose.Cells | C# Aspose.Cells example for positioning shapes behind cells
// Tags: add rectangle shape Aspose.Cells | negative Z-order ToFrontOrBack method | shape behind gridlines Excel | ZOrderPosition property usage | save workbook Xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The code creates a new workbook, adds a rectangle shape to the first worksheet, moves the shape far back by calling ToFrontOrBack with a negative value (-5), prints the resulting ZOrderPosition, and saves the file as ShapeBehindGridlines.xlsx to confirm the shape is positioned beneath the gridlines.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a rectangle shape (topRow, top, leftColumn, left, height, width)
            Shape shape = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 150, 150);

            // Send the shape far back in the Z‑order using a negative value.
            // Negative orders move the shape toward the back.
            int negativeZOrder = -5;
            shape.ToFrontOrBack(negativeZOrder);

            // Output the resulting Z‑order position.
            Console.WriteLine($"Shape ZOrderPosition after ToFrontOrBack({negativeZOrder}): {shape.ZOrderPosition}");

            // Save the workbook to verify the shape positioning.
            string outputPath = "ShapeBehindGridlines.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
