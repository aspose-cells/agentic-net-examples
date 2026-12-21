// Title: Add overlapping rectangle shapes and bring one forward by adjusting Z‑order with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# move shape to front of other shapes in worksheet | Change Z order of overlapping shapes using Aspose.Cells .NET | Bring a rectangle shape forward in an Excel file with Aspose.Cells | Reorder shapes in Aspose.Cells workbook programmatically C# | How to adjust shape stacking order in Excel using Aspose.Cells API
// Tags: Aspose.Cells shape ordering API | C# adjust shape Z-order in Excel worksheet | overlapping rectangle shapes Aspose.Cells | move shape forward in .xlsx using Aspose.Cells | Aspose.Cells ToFrontOrBack usage example

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeZOrderDemo
{
    // Demonstrates adding two overlapping rectangle shapes to a worksheet, sending one shape to the back, then bringing it forward by manipulating Z‑order with the ToFrontOrBack method, and saving the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define paths for input and output workbooks
            string inputPath = "InputWorkbook.xlsx";
            string outputPath = "ShapeZOrderDemo.xlsx";

            Workbook workbook = null;

            try
            {
                // Try to load an existing workbook; if it does not exist, create a new one
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook.");
                    workbook = new Workbook();
                }

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DemoSheet";

                // Add two overlapping rectangle shapes
                // Shape parameters: upper left row, upper left column, top offset, left offset, height, width
                // Using pixel units for offsets and size
                Shape shape1 = worksheet.Shapes.AddRectangle(2, 2, 0, 0, 150, 150);
                shape1.Name = "BaseRectangle";
                shape1.AlternativeText = "Base rectangle shape";
                shape1.Fill.FillType = FillType.Solid;
                shape1.Fill.SolidFill.Color = System.Drawing.Color.LightCoral;
                shape1.Line.Weight = 2;
                shape1.Line.DashStyle = MsoLineDashStyle.Solid;

                Shape shape2 = worksheet.Shapes.AddRectangle(3, 3, 30, 30, 150, 150);
                shape2.Name = "TopRectangle";
                shape2.AlternativeText = "Top rectangle shape (will be moved forward)";
                shape2.Fill.FillType = FillType.Solid;
                shape2.Fill.SolidFill.Color = System.Drawing.Color.LightGreen;
                shape2.Line.Weight = 2;
                shape2.Line.DashStyle = MsoLineDashStyle.Solid;

                // At this point, shape2 was added after shape1, so it is already in front.
                // To demonstrate Z‑order manipulation, we first send shape2 to the back,
                // then bring it forward again using ToFrontOrBack.
                Console.WriteLine("Sending shape2 to the back...");
                shape2.ToFrontOrBack(-1); // negative value sends to back (one position)

                // Verify current Z‑order by moving shape2 forward two positions
                Console.WriteLine("Bringing shape2 forward by two positions...");
                shape2.ToFrontOrBack(2); // positive value moves forward

                // Optionally, you can also move shape1 backward (if there were more shapes)
                // shape1.ToFrontOrBack(-1);

                // Save the workbook
                Console.WriteLine($"Saving workbook to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Dispose workbook if needed (Aspose.Cells implements IDisposable)
                if (workbook != null)
                {
                    workbook.Dispose();
                }
            }
        }
    }
}
