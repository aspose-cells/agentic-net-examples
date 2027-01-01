using System;
using System.Drawing;
using Aspose.Cells;

namespace ApplyBackgroundToIntersectedNamedRanges
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate some sample data (optional, just for visual reference).
                // -----------------------------------------------------------------
                for (int row = 0; row < 10; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        worksheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // -----------------------------------------------------------------
                // 3. Define two ranges.
                //    Range1 : A1:C5
                //    Range2 : B3:D7
                // -----------------------------------------------------------------
                Aspose.Cells.Range range1 = worksheet.Cells.CreateRange("A1:C5");
                Aspose.Cells.Range range2 = worksheet.Cells.CreateRange("B3:D7");

                // -----------------------------------------------------------------
                // 4. Get the intersected area of the two ranges.
                // -----------------------------------------------------------------
                Aspose.Cells.Range intersected = range1.Intersect(range2);
                if (intersected == null)
                {
                    Console.WriteLine("The two ranges do not intersect. No background will be applied.");
                }
                else
                {
                    Console.WriteLine($"Intersection found: {intersected.RefersTo}");

                    // -----------------------------------------------------------------
                    // 5. Create a style with a solid background color.
                    // -----------------------------------------------------------------
                    Style style = workbook.CreateStyle();
                    style.ForegroundColor = Color.Yellow;          // Desired background color
                    style.Pattern = BackgroundType.Solid;          // Solid fill

                    // Indicate which style attributes should be applied.
                    StyleFlag flag = new StyleFlag();
                    flag.CellShading = true;                       // Apply background/foreground colors

                    // -----------------------------------------------------------------
                    // 6. Apply the style to the intersected range.
                    // -----------------------------------------------------------------
                    intersected.ApplyStyle(style, flag);
                }

                // -----------------------------------------------------------------
                // 7. Save the workbook as XLSX.
                // -----------------------------------------------------------------
                string outputPath = "IntersectedNamedRanges.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any unexpected error will be reported here.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}