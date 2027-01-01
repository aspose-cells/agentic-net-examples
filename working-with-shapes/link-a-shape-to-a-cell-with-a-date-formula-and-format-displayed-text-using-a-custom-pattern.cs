using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Put a date formula in cell A1 (e.g., TODAY())
            Cell dateCell = worksheet.Cells["A1"];
            dateCell.Formula = "=TODAY()";

            // Apply a custom date format to the cell (e.g., 25-Dec-2023)
            Style dateStyle = dateCell.GetStyle();
            dateStyle.Custom = "dd-MMM-yyyy";
            dateCell.SetStyle(dateStyle);

            // Add a rectangle shape to the worksheet
            // Parameters: drawing type, upper left row, upper left column, top, left, width, height
            Shape shape = worksheet.Shapes.AddShape(MsoDrawingType.Rectangle, 2, 0, 0, 0, 100, 200);

            // Link the shape's displayed text to cell A1 using the TEXT function
            shape.Text = "=TEXT(A1,\"dd-MMM-yyyy\")";

            // Optional: format the shape's text appearance
            shape.Font.Name = "Calibri";
            shape.Font.Size = 12;
            shape.Font.Color = Color.Blue;

            // Determine output file path
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "LinkedShape.xlsx");

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}