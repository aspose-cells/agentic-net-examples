using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace TimelineShadowDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate sample data that will be visualized as a timeline
                // -----------------------------------------------------------------
                // Header
                sheet.Cells["A1"].PutValue("Date");
                sheet.Cells["B1"].PutValue("Event");

                // Sample timeline entries
                sheet.Cells["A2"].PutValue(new DateTime(2023, 1, 15));
                sheet.Cells["B2"].PutValue("Project Kick‑off");

                sheet.Cells["A3"].PutValue(new DateTime(2023, 3, 1));
                sheet.Cells["B3"].PutValue("Phase 1 Complete");

                sheet.Cells["A4"].PutValue(new DateTime(2023, 6, 20));
                sheet.Cells["B4"].PutValue("Mid‑Project Review");

                sheet.Cells["A5"].PutValue(new DateTime(2023, 9, 10));
                sheet.Cells["B5"].PutValue("Phase 2 Complete");

                sheet.Cells["A6"].PutValue(new DateTime(2023, 12, 31));
                sheet.Cells["B6"].PutValue("Project Closure");

                // Format the date column
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Number = 14; // Short date format
                sheet.Cells["A2:A6"].SetStyle(dateStyle);

                // -----------------------------------------------------------------
                // 3. Insert a shape that will act as a visual timeline line
                // -----------------------------------------------------------------
                // Add a thin horizontal rectangle (acts as a line)
                // Position: row 2, column 3 (C2) – spanning columns C to G
                Shape timelineShape = sheet.Shapes.AddRectangle(1, 2, 1, 2, 400, 2);
                timelineShape.Name = "TimelineLine";

                // Set line weight (color setting omitted for compatibility)
                timelineShape.Line.Weight = 2.0; // 2 points

                // -----------------------------------------------------------------
                // 4. Apply a shadow effect to the timeline shape (if supported)
                // -----------------------------------------------------------------
                try
                {
                    ShadowEffect shadow = timelineShape.ShadowEffect;
                    if (shadow != null)
                    {
                        // Configure shadow properties
                        shadow.Blur = 5;               // Blur radius in points
                        shadow.Distance = 8;           // Distance from the shape in points
                        shadow.Transparency = 0.4;     // 40% transparent shadow
                        shadow.Size = 100;             // Size of the shadow (percentage)
                        // Note: RotWithShape is not available for ShadowEffect; omitted.
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Shadow effect configuration failed: " + ex.Message);
                }

                // -----------------------------------------------------------------
                // 5. Prepare image rendering options (PNG with transparency)
                // -----------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,
                    Transparent = true,               // Enable transparent background
                    HorizontalResolution = 300,       // High‑resolution output
                    VerticalResolution = 300
                };

                // -----------------------------------------------------------------
                // 6. Render the worksheet (first page) to a PNG file
                // -----------------------------------------------------------------
                SheetRender renderer = new SheetRender(sheet, imgOptions);
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "TimelineWithShadow.png");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath) ?? Directory.GetCurrentDirectory();
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Render page 0 (the only page in this simple example)
                renderer.ToImage(0, outputPath);

                Console.WriteLine($"Timeline image successfully saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the timeline image:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}