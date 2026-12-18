// Title: Render a Sparkline as a Transparent PNG into a MemoryStream using Aspose.Cells for .NET
// Common Searches: how to export a sparkline to a PNG stream with Aspose.Cells in C# | Aspose.Cells C# render sparkline image to memory stream for PDF embedding | convert Excel sparkline to high‑resolution PNG using Aspose.Cells | C# generate sparkline bitmap from workbook and obtain MemoryStream | Aspose.Cells sparkline ToImage method example with transparent PNG
// Tags: Aspose.Cells sparkline ToImage PNG | render sparkline to MemoryStream C# | transparent PNG sparkline Aspose.Cells | ImageOrPrintOptions high resolution PNG | embed sparkline image into PDF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace SparklineToMemoryStreamDemo
{
    // The sample creates a workbook, fills cells A1:A10 with random data, adds a line‑type sparkline in B1, customizes markers, and uses ImageOrPrintOptions to render the first sparkline as a high‑resolution transparent PNG directly into a MemoryStream. The stream is reset for further use (e.g., PDF generation) and optionally saved to a file, while the workbook is saved to verify the sparkline in Excel.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the sparkline (A1:A10)
                Random rnd = new Random();
                for (int i = 0; i < 10; i++)
                {
                    sheet.Cells[i, 0].PutValue(rnd.Next(10, 100));
                }

                // 3. Define the location where the sparkline will be placed (B1)
                CellArea location = new CellArea
                {
                    StartRow = 0,
                    EndRow = 0,
                    StartColumn = 1, // Column B
                    EndColumn = 1
                };

                // 4. Add a sparkline group (Line type) with data range A1:A10 and location B1
                int groupIndex = sheet.SparklineGroups.Add(SparklineType.Line, "A1:A10", false, location);
                SparklineGroup sparklineGroup = sheet.SparklineGroups[groupIndex];

                // Optional: customize sparkline appearance
                sparklineGroup.ShowMarkers = true;
                sparklineGroup.ShowHighPoint = true;
                sparklineGroup.ShowLowPoint = true;
                sparklineGroup.ShowFirstPoint = true;
                sparklineGroup.ShowLastPoint = true;

                // 5. Prepare image rendering options
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    Transparent = true
                };

                // 6. Render the first sparkline to a memory stream
                if (sparklineGroup.Sparklines.Count > 0)
                {
                    Sparkline sparkline = sparklineGroup.Sparklines[0];
                    using (MemoryStream sparklineStream = new MemoryStream())
                    {
                        try
                        {
                            // Write the sparkline image into the stream
                            sparkline.ToImage(sparklineStream, imgOptions);
                            sparklineStream.Position = 0; // Reset for later reading

                            Console.WriteLine($"Sparkline rendered to memory stream. Size = {sparklineStream.Length} bytes.");

                            // Save the image to a file for verification
                            File.WriteAllBytes("sparkline.png", sparklineStream.ToArray());

                            // The stream can now be passed to PDF generation libraries.
                        }
                        catch (Exception imgEx)
                        {
                            Console.WriteLine($"Error rendering sparkline to image: {imgEx.Message}");
                        }
                    }
                }
                else
                {
                    Console.WriteLine("No sparkline was created in the group.");
                }

                // 7. Save the workbook to verify the sparkline appears in Excel
                workbook.Save("SparklineDemo.xlsx", SaveFormat.Xlsx);
                Console.WriteLine("Workbook with sparkline saved as 'SparklineDemo.xlsx'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
