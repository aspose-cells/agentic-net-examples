using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace TimelineChartToTiff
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
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate sample data:
                //    Column A – Dates (only weekdays)
                //    Column B – Random numeric values
                // -----------------------------------------------------------------
                DateTime startDate = new DateTime(2023, 1, 1);
                Random rnd = new Random();
                int row = 0;

                for (int i = 0; i < 31; i++)
                {
                    DateTime cur = startDate.AddDays(i);
                    // Skip Saturday and Sunday
                    if (cur.DayOfWeek == DayOfWeek.Saturday || cur.DayOfWeek == DayOfWeek.Sunday)
                        continue;

                    // Put date value
                    cells[row, 0].PutValue(cur);
                    // Apply short date format (Number = 14)
                    Style dateStyle = cells[row, 0].GetStyle();
                    dateStyle.Number = 14;
                    cells[row, 0].SetStyle(dateStyle);

                    // Put random numeric value
                    cells[row, 1].PutValue(rnd.Next(50, 150));
                    row++;
                }

                // -----------------------------------------------------------------
                // 3. Add a line chart (used as a timeline)
                // -----------------------------------------------------------------
                // Chart placed from C3 (row 2, column 2) to L20 (row 20, column 11)
                int chartIndex = sheet.Charts.Add(ChartType.Line, 2, 2, 20, 11);
                Chart timeline = sheet.Charts[chartIndex];

                // Set the data range for the chart (A1:B<lastRow>)
                string dataRange = $"A1:B{row}";
                timeline.SetChartDataRange(dataRange, true);

                // -----------------------------------------------------------------
                // 4. (Optional) Configure the Category (X) axis
                // -----------------------------------------------------------------
                // Some versions support setting a number format for the axis.
                // This block is kept safe – if the property is unavailable, it is ignored.
                try
                {
                    Axis categoryAxis = timeline.CategoryAxis;
                    // Attempt to set a date format; ignore if not supported.
                    // The NumberFormat property may not exist in all versions.
                    // Uncomment the following line if your version supports it:
                    // categoryAxis.NumberFormat = "mmm yyyy";
                }
                catch
                {
                    // Axis configuration not supported in this version; continue without it.
                }

                // -----------------------------------------------------------------
                // 5. Prepare high‑quality TIFF image options
                // -----------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    HorizontalResolution = 300,   // DPI
                    VerticalResolution = 300,     // DPI
                    TiffCompression = TiffCompression.CompressionLZW,
                    TiffColorDepth = ColorDepth.Format24bpp
                };

                // -----------------------------------------------------------------
                // 6. Render the chart to a TIFF file
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "TimelineChart.tiff");
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                try
                {
                    // Save the chart as a TIFF image using the specified options
                    timeline.ToImage(outputPath, imgOptions);
                    Console.WriteLine("Timeline chart successfully saved as high‑quality TIFF at:");
                    Console.WriteLine(outputPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to save the chart as TIFF:");
                    Console.WriteLine(ex.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the timeline chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}