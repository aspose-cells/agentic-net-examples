// Title: How to create overlapping rectangle shapes, assign Z‑order positions, and verify rendering order with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set ZOrderPosition for overlapping shapes | bring a shape to front in an Excel worksheet using Aspose.Cells | list shapes sorted by Z order in Aspose.Cells workbook | check rendering order of rectangle shapes after changing Z order with Aspose.Cells | save Excel file with overlapping shapes preserving Z order using Aspose.Cells .NET
// Tags: Aspose.Cells shape ZOrderPosition | Aspose.Cells shape ToFrontOrBack | Aspose.Cells sort shapes by Z order | Aspose.Cells overlapping rectangle shapes | Aspose.Cells save workbook Xlsx with shape order

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeZOrderDemo
{
    // The example creates a new workbook, adds three overlapping rectangle shapes with distinct fill colors, assigns explicit ZOrderPosition values (0 frontmost, 1, 2 backmost), prints the initial order, moves the third shape to the front using ToFrontOrBack, prints the updated order, sorts shapes by ZOrderPosition to display the rendering sequence, and saves the workbook as ShapeZOrderDemo.xlsx for visual verification.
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
                // 2. Add three overlapping rectangle shapes.
                //    The parameters are: upper left row, upper left column,
                //    top offset (pixels), left offset (pixels), height (pixels),
                //    width (pixels).
                // -----------------------------------------------------------------
                Shape shape1 = worksheet.Shapes.AddRectangle(5, 2, 0, 0, 120, 120);
                Shape shape2 = worksheet.Shapes.AddRectangle(6, 3, 0, 0, 120, 120);
                Shape shape3 = worksheet.Shapes.AddRectangle(7, 4, 0, 0, 120, 120);

                // Give each shape a distinct fill colour so the overlap is visible.
                shape1.Fill.FillType = FillType.Solid;
                shape1.Fill.SolidFill.Color = System.Drawing.Color.LightCoral;

                shape2.Fill.FillType = FillType.Solid;
                shape2.Fill.SolidFill.Color = System.Drawing.Color.LightGreen;

                shape3.Fill.FillType = FillType.Solid;
                shape3.Fill.SolidFill.Color = System.Drawing.Color.LightBlue;

                // -----------------------------------------------------------------
                // 3. Assign explicit Z‑order positions.
                //    Lower ZOrderPosition means the shape is drawn **in front** of
                //    shapes with higher values.
                // -----------------------------------------------------------------
                shape1.ZOrderPosition = 0; // frontmost
                shape2.ZOrderPosition = 1;
                shape3.ZOrderPosition = 2; // backmost

                Console.WriteLine("Initial Z‑order positions:");
                PrintZOrder(worksheet);

                // -----------------------------------------------------------------
                // 4. Change the order: bring shape3 to the front using ToFrontOrBack.
                //    Positive value moves the shape forward; negative moves it back.
                // -----------------------------------------------------------------
                shape3.ToFrontOrBack(3); // move shape3 three steps forward (to front)

                Console.WriteLine("\nAfter moving shape3 to the front (ToFrontOrBack):");
                PrintZOrder(worksheet);

                // -----------------------------------------------------------------
                // 5. Verify that the Z‑order values reflect the expected rendering order.
                //    The shape with ZOrderPosition == 0 should be rendered on top.
                // -----------------------------------------------------------------
                Console.WriteLine("\nRendering order (front to back):");
                foreach (Shape s in GetShapesSortedByZOrder(worksheet))
                {
                    Console.WriteLine($"Shape Id={s.Id}, ZOrderPosition={s.ZOrderPosition}");
                }

                // -----------------------------------------------------------------
                // 6. Save the workbook so the visual result can be inspected.
                // -----------------------------------------------------------------
                string outFile = "ShapeZOrderDemo.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outFile}'. Open it to see the overlapping shapes.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void PrintZOrder(Worksheet sheet)
        {
            foreach (Shape s in sheet.Shapes)
            {
                Console.WriteLine($"Shape Id={s.Id}, Type={s.AutoShapeType}, ZOrderPosition={s.ZOrderPosition}");
            }
        }

        /// <summary>
        /// Returns the shapes sorted from frontmost (lowest ZOrderPosition) to backmost.
        /// </summary>
        private static System.Collections.Generic.IEnumerable<Shape> GetShapesSortedByZOrder(Worksheet sheet)
        {
            var list = new System.Collections.Generic.List<Shape>();
            foreach (Shape s in sheet.Shapes)
            {
                list.Add(s);
            }
            list.Sort((a, b) => a.ZOrderPosition.CompareTo(b.ZOrderPosition));
            return list;
        }
    }
}
