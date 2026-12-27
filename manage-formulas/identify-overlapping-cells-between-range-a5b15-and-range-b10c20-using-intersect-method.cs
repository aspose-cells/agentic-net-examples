using System;
using System.Drawing;
using Aspose.Cells;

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

            // Fill sample data for visualization
            for (int row = 0; row < 25; row++)
            {
                for (int col = 0; col < 5; col++)
                {
                    cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Define the two ranges using Aspose.Cells.Range to avoid ambiguity with System.Range
            Aspose.Cells.Range rangeA = cells.CreateRange("A5", "B15");
            Aspose.Cells.Range rangeB = cells.CreateRange("B10", "C20");

            // Find the intersecting range
            Aspose.Cells.Range intersectRange = rangeA.Intersect(rangeB);

            if (intersectRange != null)
            {
                Console.WriteLine($"Intersection found: {intersectRange.Address}");

                // Highlight intersecting cells
                Style highlightStyle = workbook.CreateStyle();
                highlightStyle.ForegroundColor = Color.Yellow;
                highlightStyle.Pattern = BackgroundType.Solid;

                StyleFlag flag = new StyleFlag { All = true };
                intersectRange.ApplyStyle(highlightStyle, flag);
            }
            else
            {
                Console.WriteLine("No intersection between the specified ranges.");
            }

            // Save the workbook
            string outputPath = "IntersectionDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}