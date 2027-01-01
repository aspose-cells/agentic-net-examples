using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Put a numeric value into cell A1
            cells["A1"].PutValue(1234.567);

            // Define a custom number format using the TEXT function
            // Example format: currency with two decimal places
            string customTextFormula = "=TEXT(A1,\"$#,##0.00\")";

            // Add a rectangle shape to the worksheet
            // Parameters: upper left row, top offset (pixels), upper left column, left offset (pixels), height (pixels), width (pixels)
            Shape shape = sheet.Shapes.AddRectangle(2, 0, 2, 0, 50, 200);

            // Link the shape's text to the cell using the TEXT formula
            shape.Text = customTextFormula;

            // Force calculation of formulas so the shape's text reflects the evaluated value
            workbook.CalculateFormula();

            // Retrieve the evaluated text from the shape
            string evaluatedText = shape.Text;

            // Output the result to the console
            Console.WriteLine("Cell A1 value: " + cells["A1"].Value);
            Console.WriteLine("Shape linked text (using TEXT function): " + evaluatedText);

            // Save the workbook to a file
            string outputPath = "ShapeLinkDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine("Workbook saved to: " + outputPath);
        }
    }
}