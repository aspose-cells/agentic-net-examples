// Title: Create a rectangle shape, link it to a cell, convert its text to a numeric value, and verify the result with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add rectangle shape and set LinkedCell property | convert shape text to a number using double.Parse in Aspose.Cells | write numeric value from shape to linked cell with Cell.Value in .NET | verify linked cell contains a double after linking a shape in Aspose.Cells example | save workbook as XLSX after linking a shape using Aspose.Cells C#
// Tags: add rectangle shape linked cell Aspose.Cells | shape text to double conversion Aspose.Cells | linked cell numeric assignment C# | Cell.Value double write Aspose.Cells | export workbook to xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkAndValueDemo
{
    // The sample creates a new workbook, adds a rectangle shape at B2, sets its text to "123", links the shape to cell A1, parses the text to a double, assigns the numeric value to the linked cell via Cell.Value, prints verification details, and saves the workbook as ShapeLinkedCellDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a rectangle shape to the worksheet
                // Parameters: upperLeftRow, upperLeftColumn, upperLeftPixel, upperLeftPixel, height, width
                // Here we place the shape starting at cell B2 (row 1, column 1) with size 100x200 pixels
                Shape rectangle = worksheet.Shapes.AddRectangle(1, 1, 0, 0, 100, 200);

                // Set the text of the shape to a numeric string
                rectangle.Text = "123";

                // Link the shape to cell A1 (the linked cell will hold the shape's value)
                // Note: For generic shapes the LinkedCell property does not automatically push the text,
                // so we will manually transfer the value.
                rectangle.LinkedCell = "$A$1";

                // Convert the shape's text to a number using the VALUE concept (double.Parse)
                double numericValue;
                if (!double.TryParse(rectangle.Text, out numericValue))
                {
                    Console.WriteLine("Failed to convert shape text to a numeric value.");
                    return;
                }

                // Write the numeric value into the linked cell using the Cell.Value property
                Cell linkedCell = worksheet.Cells["A1"];
                linkedCell.Value = numericValue; // This stores the number, not the string

                // Verify that the cell now contains the numeric value
                Console.WriteLine($"Shape Text: {rectangle.Text}");
                Console.WriteLine($"Linked Cell Address: {rectangle.LinkedCell}");
                Console.WriteLine($"Cell A1 Value (as double): {linkedCell.DoubleValue}");
                Console.WriteLine($"Cell A1 Value (as string): {linkedCell.StringValue}");

                // Save the workbook to verify the result visually if needed
                string outputPath = "ShapeLinkedCellDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
