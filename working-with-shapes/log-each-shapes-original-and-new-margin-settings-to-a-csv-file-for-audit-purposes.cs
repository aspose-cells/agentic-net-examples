using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class ShapeMarginAudit
{
    static void Main()
    {
        try
        {
            const string inputPath = "InputWorkbook.xlsx";
            const string csvPath = "ShapeMarginAudit.csv";
            const string outputPath = "ModifiedWorkbook.xlsx";

            // Verify that the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Prepare CSV content
            StringBuilder csvBuilder = new StringBuilder();
            csvBuilder.AppendLine("ShapeName,OriginalTop,OriginalLeft,OriginalBottom,OriginalRight,NewTop,NewLeft,NewBottom,NewRight");

            // Iterate through worksheets and shapes
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                foreach (Shape shape in sheet.Shapes)
                {
                    // Capture original integer positions and sizes
                    int originalTop = shape.Top;
                    int originalLeft = shape.Left;
                    int originalHeight = shape.Height;
                    int originalWidth = shape.Width;
                    int originalBottom = originalTop + originalHeight;
                    int originalRight = originalLeft + originalWidth;

                    // Example modification: increase each margin by 5 points
                    shape.Top = originalTop + 5;
                    shape.Left = originalLeft + 5;
                    shape.Height = originalHeight + 5;
                    shape.Width = originalWidth + 5;

                    // Capture new values after modification
                    int newTop = shape.Top;
                    int newLeft = shape.Left;
                    int newBottom = newTop + shape.Height;
                    int newRight = newLeft + shape.Width;

                    // Append CSV line
                    csvBuilder.AppendLine($"{shape.Name},{originalTop},{originalLeft},{originalBottom},{originalRight},{newTop},{newLeft},{newBottom},{newRight}");
                }
            }

            // Write CSV audit file
            File.WriteAllText(csvPath, csvBuilder.ToString());

            // Save the modified workbook
            workbook.Save(outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}