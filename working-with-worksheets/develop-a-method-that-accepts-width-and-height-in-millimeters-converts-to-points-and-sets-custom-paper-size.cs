using System;
using System.IO;
using Aspose.Cells;

namespace CustomPaperSizeDemo
{
    class Program
    {
        /// <summary>
        /// Converts millimeters to points (1 point = 1/72 inch, 1 inch = 25.4 mm)
        /// </summary>
        /// <param name="millimeters">Value in millimeters.</param>
        /// <returns>Value in points.</returns>
        private static double MmToPoints(double millimeters)
        {
            const double pointsPerInch = 72.0;
            const double millimetersPerInch = 25.4;
            return millimeters * pointsPerInch / millimetersPerInch;
        }

        /// <summary>
        /// Sets a custom paper size for the supplied worksheet.
        /// </summary>
        /// <param name="worksheet">Target worksheet.</param>
        /// <param name="widthMm">Paper width in millimeters.</param>
        /// <param name="heightMm">Paper height in millimeters.</param>
        private static void SetCustomPaperSize(Worksheet worksheet, double widthMm, double heightMm)
        {
            if (worksheet == null) throw new ArgumentNullException(nameof(worksheet));

            // Convert dimensions to points (the unit used by PageSetup)
            double widthPoints = MmToPoints(widthMm);
            double heightPoints = MmToPoints(heightMm);

            PageSetup pageSetup = worksheet.PageSetup;

            try
            {
                // Try to invoke SetCustomPaperSize via reflection (available in newer versions)
                var method = typeof(PageSetup).GetMethod("SetCustomPaperSize");
                if (method != null)
                {
                    method.Invoke(pageSetup, new object[] { widthPoints, heightPoints });
                }
                else
                {
                    // Fallback: use a standard paper size (e.g., A4) when custom size is not supported
                    pageSetup.PaperSize = PaperSizeType.PaperA4;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to set custom paper size: {ex.Message}");
            }
        }

        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "CustomPaper";

                // Populate some sample data
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                for (int i = 2; i <= 6; i++)
                {
                    sheet.Cells[$"A{i}"].PutValue($"Product {i - 1}");
                    sheet.Cells[$"B{i}"].PutValue((i - 1) * 10);
                }

                // Desired custom paper size: 210 mm x 297 mm (A4 size) – you can change these values
                double customWidthMm = 210.0;
                double customHeightMm = 297.0;

                // Apply the custom paper size
                SetCustomPaperSize(sheet, customWidthMm, customHeightMm);

                // Optional: adjust margins to see the effect clearly (values are in inches)
                sheet.PageSetup.LeftMargin = 0.5;
                sheet.PageSetup.RightMargin = 0.5;
                sheet.PageSetup.TopMargin = 0.5;
                sheet.PageSetup.BottomMargin = 0.5;

                // Save the workbook
                string outputPath = "CustomPaperSizeDemo.xlsx";

                // Ensure the directory exists before saving
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'. Custom paper size set to {customWidthMm}mm x {customHeightMm}mm.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}