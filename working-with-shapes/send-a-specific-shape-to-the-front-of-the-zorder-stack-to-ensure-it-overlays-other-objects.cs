using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsShapeZOrderDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;
            try
            {
                // Load existing workbook if it exists; otherwise create a new one
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Created a new workbook.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // Work with the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "DemoSheet";

            Shape shape1 = null;
            Shape shape2 = null;

            try
            {
                // Use existing shapes if there are at least two; otherwise add two overlapping rectangles
                if (worksheet.Shapes.Count >= 2)
                {
                    shape1 = worksheet.Shapes[0];
                    shape2 = worksheet.Shapes[1];
                    Console.WriteLine("Using the first two existing shapes in the worksheet.");
                }
                else
                {
                    // Add first rectangle (blue, semi‑transparent)
                    shape1 = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 150, 150);
                    shape1.Fill.FillType = FillType.Solid;
                    shape1.Fill.SolidFill.Color = System.Drawing.Color.FromArgb(128, System.Drawing.Color.LightBlue);
                    shape1.Line.Weight = 2;
                    shape1.Line.DashStyle = MsoLineDashStyle.Solid;

                    // Add second rectangle (green, semi‑transparent) that overlaps the first
                    shape2 = worksheet.Shapes.AddRectangle(4, 0, 4, 0, 150, 150);
                    shape2.Fill.FillType = FillType.Solid;
                    shape2.Fill.SolidFill.Color = System.Drawing.Color.FromArgb(128, System.Drawing.Color.LightGreen);
                    shape2.Line.Weight = 2;
                    shape2.Line.DashStyle = MsoLineDashStyle.Solid;

                    Console.WriteLine("Added two overlapping rectangle shapes.");
                }

                // Bring shape2 to the front of the Z‑order stack
                int stepsToFront = 100; // Large positive number guarantees front placement
                shape2.ToFrontOrBack(stepsToFront);
                int shape2Position = worksheet.Shapes.IndexOf(shape2);
                Console.WriteLine($"Moved shape2 to the front using ToFrontOrBack({stepsToFront}). New Z‑order position: {shape2Position}");

                // Display current Z‑order (back to front)
                Console.WriteLine("Current Z‑order of shapes (back to front):");
                for (int i = 0; i < worksheet.Shapes.Count; i++)
                {
                    Shape s = worksheet.Shapes[i];
                    Console.WriteLine($"  Shape Type {s.AutoShapeType}, Z‑order Position {i}");
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" with shape2 on top.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing shapes: {ex.Message}");
            }
        }
    }
}