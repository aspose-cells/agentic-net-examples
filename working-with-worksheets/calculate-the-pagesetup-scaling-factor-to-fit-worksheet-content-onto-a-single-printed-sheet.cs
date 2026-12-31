using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace PageScaleCalculator
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// </summary>
        /// <param name="args">
        /// Optional command‑line arguments.
        /// args[0] – path to an existing Excel file. If omitted, a sample workbook is created in‑memory.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Determine source workbook
                Workbook workbook;
                string sourcePath = args.Length > 0 ? args[0] : string.Empty;

                if (!string.IsNullOrWhiteSpace(sourcePath) && File.Exists(sourcePath))
                {
                    Console.WriteLine($"Loading workbook from \"{sourcePath}\"...");
                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    Console.WriteLine("No valid input file supplied. Creating a sample workbook in memory.");
                    workbook = CreateSampleWorkbook();
                }

                // Work with the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Console.WriteLine($"Processing worksheet: \"{sheet.Name}\"");

                // Configure page setup to fit everything onto a single printed sheet
                PageSetup pageSetup = sheet.PageSetup;
                pageSetup.FitToPagesWide = 1;   // Fit to 1 page wide
                pageSetup.FitToPagesTall = 1;   // Fit to 1 page tall
                pageSetup.Zoom = 100;           // Ensure Zoom is not overriding the fit‑to settings

                // Optional: define a print area that covers the used range
                string usedRange = sheet.Cells.MaxDisplayRange.RefersTo;
                pageSetup.PrintArea = usedRange;
                Console.WriteLine($"Print area set to: {usedRange}");

                // Apply a simple style to the used range (demonstration)
                Style style = workbook.CreateStyle();
                style.Font.Name = "Arial";
                style.Font.Size = 10;
                style.HorizontalAlignment = TextAlignmentType.Center;
                style.VerticalAlignment = TextAlignmentType.Center;

                // Apply the style to the entire used range
                sheet.Cells.ApplyStyle(style, new StyleFlag { All = true });

                // Create rendering options – we only need them to instantiate SheetRender
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    OnePagePerSheet = true,
                    ImageType = ImageType.Png
                };

                // Instantiate SheetRender after page‑setup changes
                SheetRender renderer = null;
                try
                {
                    renderer = new SheetRender(sheet, renderOptions);

                    // Retrieve the calculated page scale
                    double pageScale = renderer.PageScale; // Returns a factor (e.g., 0.75 for 75%)
                    Console.WriteLine($"Calculated PageScale: {pageScale:F4} (i.e., {pageScale * 100:F2}% of original size)");

                    // Demonstrate that the scale indeed fits on one page by rendering the first page
                    string outputImage = "RenderedPage.png";
                    renderer.ToImage(0, outputImage);
                    Console.WriteLine($"First page rendered to \"{outputImage}\" for visual verification.");
                }
                finally
                {
                    // Release resources if renderer was created
                    renderer?.Dispose();
                }

                // If the workbook was created on‑the‑fly, optionally save it for inspection
                if (string.IsNullOrWhiteSpace(sourcePath))
                {
                    string samplePath = "SampleWorkbook.xlsx";
                    workbook.Save(samplePath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved as \"{samplePath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while calculating the page scale:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Generates a simple workbook with sample data for demonstration purposes.
        /// </summary>
        /// <returns>A Workbook instance populated with sample rows and columns.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate 50 rows × 10 columns with incremental values
            for (int row = 0; row < 50; row++)
            {
                for (int col = 0; col < 10; col++)
                {
                    ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Apply a simple style to make the output more realistic
            Style style = wb.CreateStyle();
            style.Font.Name = "Arial";
            style.Font.Size = 10;
            style.Font.IsBold = false;
            style.HorizontalAlignment = TextAlignmentType.Center;
            style.VerticalAlignment = TextAlignmentType.Center;

            // Apply the style to the populated range
            ws.Cells.ApplyStyle(style, new StyleFlag { All = true });

            return wb;
        }
    }
}