using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeZOrderDemo
{
    class Program
    {
        /// <summary>
        /// Determines the Z‑order of all shapes in a worksheet, identifies the most important WordArt
        /// (based on the largest area), and brings that WordArt to the front.
        /// </summary>
        static void Main(string[] args)
        {
            const string inputPath = "InputShapes.xlsx";
            const string outputPath = "OutputShapes.xlsx";

            try
            {
                // -----------------------------------------------------------------
                // 1. Load or create a workbook with shapes.
                // -----------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // Add a few regular shapes.
                    ws.Shapes.AddRectangle(2, 2, 0, 0, 120, 80); // Rectangle

                    // Add an ellipse (Oval) using AddAutoShape.
                    ws.Shapes.AddAutoShape(AutoShapeType.Oval, 5, 5, 0, 0, 100, 100); // Oval

                    // Add several WordArt shapes with different sizes.
                    ws.Shapes.AddWordArt(PresetWordArtStyle.WordArtStyle1, "Small WordArt", 1, 10, 1, 10, 40, 80);
                    ws.Shapes.AddWordArt(PresetWordArtStyle.WordArtStyle2, "Medium WordArt", 3, 30, 3, 30, 80, 150);
                    ws.Shapes.AddWordArt(PresetWordArtStyle.WordArtStyle3, "Large WordArt", 6, 60, 6, 60, 150, 300);

                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook created and saved as \"{inputPath}\".");
                }

                // -----------------------------------------------------------------
                // 2. Access the first worksheet and its shape collection.
                // -----------------------------------------------------------------
                Worksheet worksheet = workbook.Worksheets[0];
                ShapeCollection shapes = worksheet.Shapes;

                if (shapes.Count == 0)
                {
                    Console.WriteLine("No shapes found in the worksheet.");
                    workbook.Save(outputPath);
                    return;
                }

                // -----------------------------------------------------------------
                // 3. Display current Z‑order (index in the collection).
                // -----------------------------------------------------------------
                Console.WriteLine("\nCurrent Z‑order (back -> front):");
                for (int i = 0; i < shapes.Count; i++)
                {
                    Shape s = shapes[i];
                    string typeInfo = s.IsWordArt ? "WordArt" : s.AutoShapeType.ToString();
                    Console.WriteLine($"  Index {i}: Type={typeInfo}, Name=\"{s.Name ?? string.Empty}\", Size={s.Width}x{s.Height}");
                }

                // -----------------------------------------------------------------
                // 4. Find the most important WordArt (largest area).
                // -----------------------------------------------------------------
                Shape mostImportantWordArt = null;
                double maxArea = -1;

                foreach (Shape shape in shapes)
                {
                    if (shape.IsWordArt)
                    {
                        double area = shape.Width * shape.Height;
                        if (area > maxArea)
                        {
                            maxArea = area;
                            mostImportantWordArt = shape;
                        }
                    }
                }

                if (mostImportantWordArt == null)
                {
                    Console.WriteLine("\nNo WordArt shapes were found. No changes applied.");
                }
                else
                {
                    Console.WriteLine($"\nMost important WordArt identified: \"{mostImportantWordArt.Name ?? string.Empty}\" (Area={maxArea})");

                    // -----------------------------------------------------------------
                    // 5. Bring the identified WordArt to the front.
                    // -----------------------------------------------------------------
                    mostImportantWordArt.ToFrontOrBack(1000);
                    Console.WriteLine("The identified WordArt has been moved to the front.");
                }

                // -----------------------------------------------------------------
                // 6. Display new Z‑order after the operation.
                // -----------------------------------------------------------------
                Console.WriteLine("\nNew Z‑order (back -> front):");
                for (int i = 0; i < shapes.Count; i++)
                {
                    Shape s = shapes[i];
                    string typeInfo = s.IsWordArt ? "WordArt" : s.AutoShapeType.ToString();
                    Console.WriteLine($"  Index {i}: Type={typeInfo}, Name=\"{s.Name ?? string.Empty}\", Size={s.Width}x{s.Height}");
                }

                // -----------------------------------------------------------------
                // 7. Save the modified workbook.
                // -----------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}