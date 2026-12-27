using System;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsExportChartImageFormatDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare the workbook (load existing or create a new one)
                // -----------------------------------------------------------------
                string inputPath = "input.xlsx";
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\".");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a sample workbook with a chart.");
                    workbook = CreateSampleWorkbookWithChart();
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // -----------------------------------------------------------------
                // 2. Configure HtmlSaveOptions to export chart images as separate files
                // -----------------------------------------------------------------
                string htmlPath = "output.html";
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    ExportImagesAsBase64 = false // keep images as separate files
                    // Note: In recent Aspose.Cells versions the ExportChartImageFormat property
                    // has been removed. Chart images are exported in the default format (PNG).
                };

                // -----------------------------------------------------------------
                // 3. Save the workbook as HTML
                // -----------------------------------------------------------------
                Console.WriteLine($"Saving workbook to HTML \"{htmlPath}\".");
                workbook.Save(htmlPath, htmlOptions);
                Console.WriteLine("HTML export completed.");

                // -----------------------------------------------------------------
                // 4. Locate the folder that contains the generated chart images
                // -----------------------------------------------------------------
                string htmlFolder = Path.GetDirectoryName(Path.GetFullPath(htmlPath)) ?? "";
                string imageFolder = Path.Combine(htmlFolder,
                    Path.GetFileNameWithoutExtension(htmlPath) + "_files");

                if (!Directory.Exists(imageFolder))
                {
                    Console.WriteLine($"Image folder \"{imageFolder}\" was not created. No images to verify.");
                    return;
                }

                // -----------------------------------------------------------------
                // 5. Verify that each chart image file is a JPEG (or PNG if JPEG not available)
                // -----------------------------------------------------------------
                string[] imageFiles = Directory.GetFiles(imageFolder)
                    .Where(f => f.EndsWith(".jpeg", StringComparison.OrdinalIgnoreCase) ||
                                f.EndsWith(".jpg", StringComparison.OrdinalIgnoreCase) ||
                                f.EndsWith(".png", StringComparison.OrdinalIgnoreCase))
                    .ToArray();

                if (imageFiles.Length == 0)
                {
                    Console.WriteLine("No image files were found in the image folder.");
                    return;
                }

                Console.WriteLine($"Found {imageFiles.Length} image file(s) in \"{imageFolder}\":");
                foreach (string imgPath in imageFiles)
                {
                    bool isJpeg = IsJpegFile(imgPath);
                    string ext = Path.GetExtension(imgPath).ToLowerInvariant();
                    string result = ext == ".jpeg" || ext == ".jpg"
                        ? (isJpeg ? "Valid JPEG" : "Invalid JPEG")
                        : "PNG (default format)";

                    Console.WriteLine($"  - {Path.GetFileName(imgPath)} : {result}");
                }

                Console.WriteLine("Verification completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a simple workbook containing sample data and a column chart.
        /// </summary>
        private static Workbook CreateSampleWorkbookWithChart()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["A2"].PutValue("Fruits");
            ws.Cells["A3"].PutValue("Vegetables");
            ws.Cells["A4"].PutValue("Grains");

            ws.Cells["B1"].PutValue("Sales");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["B3"].PutValue(80);
            ws.Cells["B4"].PutValue(150);

            // Add a column chart
            int chartIdx = ws.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = ws.Charts[chartIdx];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";
            chart.Title.Text = "Product Sales";

            return wb;
        }

        /// <summary>
        /// Checks whether the file at <paramref name="path"/> starts with the JPEG SOI marker (0xFF,0xD8).
        /// </summary>
        private static bool IsJpegFile(string path)
        {
            try
            {
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read))
                {
                    if (fs.Length < 2) return false;
                    int firstByte = fs.ReadByte();
                    int secondByte = fs.ReadByte();
                    return firstByte == 0xFF && secondByte == 0xD8;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading file \"{path}\": {ex.Message}");
                return false;
            }
        }
    }
}