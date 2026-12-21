// Title: Create a rectangle shape linked to a cell with a TEXT formula for custom date formatting using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# link shape text to a worksheet cell using the TEXT function | How to display a formatted date inside a shape with Aspose.Cells .NET | Calculate formulas so a shape shows the correct linked value in Aspose.Cells | Verify shape text matches expected date after formula evaluation in C# | Save a workbook that contains a shape linked to a cell with custom date format
// Tags: add rectangle shape linked to worksheet cell Aspose.Cells | shape text formula TEXT function Aspose.Cells | custom date format for shape text Aspose.Cells | force formula calculation for shape text Aspose.Cells | verify displayed shape text C# Aspose.Cells | save workbook with linked shape Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkToCellDemo
{
    // The example creates a new workbook, writes a specific DateTime to cell A1, adds a rectangle shape, sets its Text property to a TEXT formula ("=TEXT(A1,\"dd-mmm-yyyy\")"), forces formula calculation, reads back the shape's Text to compare with the expected formatted date, outputs PASS/FAIL, and saves the workbook as ShapeLinkedToCell.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Put a specific date value into cell A1
                // Using a known date to make verification deterministic
                DateTime sampleDate = new DateTime(2023, 12, 31);
                cells["A1"].PutValue(sampleDate);

                // Optional: set the cell's number format to a generic date (not required for TEXT function)
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Custom = "m/d/yyyy";
                cells["A1"].SetStyle(dateStyle);

                // 3. Add a rectangle shape that will display the linked text
                // Parameters: upper left row, upper left column, lower right row, lower right column, width (pixels), height (pixels)
                // Using rows/columns 2,2 to 5,5 for placement
                Shape shape = sheet.Shapes.AddRectangle(2, 2, 5, 5, 200, 50);

                // 4. Link the shape's text to the cell using the TEXT function with a custom date format
                // The formula will be: =TEXT(A1,"dd-mmm-yyyy")
                // Note: Escape double quotes inside the string
                shape.Text = "=TEXT(A1,\"dd-mmm-yyyy\")";

                // 5. Force calculation of all formulas so the shape's displayed text is updated
                workbook.CalculateFormula();

                // 6. Verify the shape's displayed text
                string displayedText = shape.Text;
                Console.WriteLine("Shape displayed text (should be formatted date): " + displayedText);

                // Expected value based on the sample date and format
                string expectedText = sampleDate.ToString("dd-MMM-yyyy");
                Console.WriteLine("Expected text: " + expectedText);
                Console.WriteLine("Verification: " + (displayedText == expectedText ? "PASS" : "FAIL"));

                // 7. Save the workbook to inspect the result manually if needed
                string outputPath = "ShapeLinkedToCell.xlsx";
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
}
