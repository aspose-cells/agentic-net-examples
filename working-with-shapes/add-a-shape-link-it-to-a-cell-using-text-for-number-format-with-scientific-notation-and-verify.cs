// Title: Add a rectangle shape linked to a worksheet cell and display its value in scientific notation using the TEXT function with Aspose.Cells for .NET
// Common Searches: how to set a shape's text to a TEXT formula that formats a cell value in scientific notation using Aspose.Cells C# | link a rectangle shape to a cell and apply scientific notation formatting in Aspose.Cells .NET | verify shape formula output matches C# scientific format in an Aspose.Cells workbook | display cell A1 value as 0.00E+00 inside a shape with Aspose.Cells API | calculate shape text after assigning =TEXT(A1,"0.00E+00") in Aspose.Cells
// Tags: add rectangle shape linked to cell Aspose.Cells | shape text formula TEXT scientific notation | evaluate shape formula Aspose.Cells .NET | compare shape evaluated text with C# format | save workbook with shape Aspose.Cells Xlsx

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkWithScientificNotation
{
    // The example creates a new workbook, writes a numeric value to cell A1, adds a rectangle shape, assigns the shape's text to the formula =TEXT(A1,"0.00E+00"), forces formula calculation, retrieves the evaluated text, compares it with the same value formatted in C# using scientific notation, prints the verification result, and saves the workbook as ShapeLinkScientificNotation.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Put a numeric value into cell A1
                double numericValue = 1234567.89;
                cells["A1"].PutValue(numericValue);

                // Add a rectangle shape to the worksheet
                // Parameters: upperLeftRow, top, upperLeftColumn, left, height, width
                Shape shape = sheet.Shapes.AddRectangle(1, 0, 1, 0, 100, 200);

                // Set the shape's text to a formula that uses TEXT with scientific notation
                // The format string "0.00E+00" forces scientific notation with two decimal places.
                shape.Text = "=TEXT(A1,\"0.00E+00\")";

                // Force formula calculation so that the shape's text is evaluated
                workbook.CalculateFormula();

                // Retrieve the evaluated text from the shape
                string evaluatedText = shape.Text;

                // Expected result using the same format (C# formatting for verification)
                string expectedText = numericValue.ToString("0.00E+00");

                // Output verification results
                Console.WriteLine("Numeric value in A1: " + numericValue);
                Console.WriteLine("Shape formula: =TEXT(A1,\"0.00E+00\")");
                Console.WriteLine("Evaluated shape text: " + evaluatedText);
                Console.WriteLine("Expected text (C# format): " + expectedText);
                Console.WriteLine("Verification: " + (evaluatedText == expectedText ? "PASS" : "FAIL"));

                // Save the workbook to verify the shape visually if needed
                string outputPath = "ShapeLinkScientificNotation.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
