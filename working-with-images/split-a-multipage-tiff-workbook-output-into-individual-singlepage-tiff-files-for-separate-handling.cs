using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsTiffSplitter
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths – adjust as needed
                string excelPath = "sample.xlsx";
                string multiTiffPath = "workbook_multi_page.tiff";

                // -----------------------------------------------------------------
                // 1. Ensure we have a workbook to work with.
                // -----------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(excelPath))
                {
                    Console.WriteLine($"Loading workbook from \"{excelPath}\"...");
                    workbook = new Workbook(excelPath);
                }
                else
                {
                    Console.WriteLine($"Workbook \"{excelPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                    workbook.Save(excelPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved to \"{excelPath}\".");
                }

                // -----------------------------------------------------------------
                // 2. Render the entire workbook to a multi‑page TIFF file.
                // -----------------------------------------------------------------
                Console.WriteLine("Rendering workbook to a multi‑page TIFF...");
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    HorizontalResolution = 200,
                    VerticalResolution = 200
                };

                WorkbookRender wbRender = new WorkbookRender(workbook, renderOptions);
                wbRender.ToImage(multiTiffPath);
                Console.WriteLine($"Multi‑page TIFF saved as \"{multiTiffPath}\".");

                // -----------------------------------------------------------------
                // 3. Split the multi‑page TIFF into single‑page TIFF files.
                // -----------------------------------------------------------------
                Console.WriteLine("Splitting the multi‑page TIFF into individual pages...");
                SplitTiffIntoPages(workbook, multiTiffPath, renderOptions);
                Console.WriteLine("All pages have been extracted.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a simple workbook with a few worksheets and sample data.
        /// </summary>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();

            // First sheet – simple table
            Worksheet ws1 = wb.Worksheets[0];
            ws1.Name = "Products";
            ws1.Cells["A1"].PutValue("Product");
            ws1.Cells["B1"].PutValue("Price");
            ws1.Cells["A2"].PutValue("Laptop");
            ws1.Cells["B2"].PutValue(999.99);
            ws1.Cells["A3"].PutValue("Smartphone");
            ws1.Cells["B3"].PutValue(499.49);
            ws1.Cells["A4"].PutValue("Tablet");
            ws1.Cells["B4"].PutValue(299.99);
            ws1.Cells["B5"].Formula = "=SUM(B2:B4)";

            // Second sheet – longer content to force multiple pages
            Worksheet ws2 = wb.Worksheets.Add("LongData");
            for (int i = 0; i < 200; i++)
            {
                ws2.Cells[i, 0].PutValue($"Row {i + 1}");
                ws2.Cells[i, 1].PutValue(i * 10);
            }

            // Third sheet – chart (optional, just to demonstrate mixed content)
            Worksheet ws3 = wb.Worksheets.Add("ChartSheet");
            ws3.Cells["A1"].PutValue("Month");
            ws3.Cells["B1"].PutValue("Sales");
            string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun" };
            double[] sales = { 1200, 1500, 1100, 1800, 1600, 2000 };
            for (int i = 0; i < months.Length; i++)
            {
                ws3.Cells[i + 1, 0].PutValue(months[i]);
                ws3.Cells[i + 1, 1].PutValue(sales[i]);
            }
            int chartIdx = ws3.Charts.Add(ChartType.Column, 5, 0, 20, 5);
            Chart chart = ws3.Charts[chartIdx];
            chart.NSeries.Add("B2:B7", true);
            chart.NSeries.CategoryData = "A2:A7";

            return wb;
        }

        /// <summary>
        /// Splits a multi‑page TIFF (generated from the workbook) into separate single‑page TIFF files.
        /// Each page is saved as "page_1.tiff", "page_2.tiff", etc. in the same folder as the source TIFF.
        /// </summary>
        /// <param name="workbook">The workbook used for rendering.</param>
        /// <param name="multiPageTiffPath">Full path to the multi‑page TIFF.</param>
        /// <param name="options">Rendering options (must match those used for the multi‑page TIFF).</param>
        private static void SplitTiffIntoPages(Workbook workbook, string multiPageTiffPath, ImageOrPrintOptions options)
        {
            try
            {
                if (!File.Exists(multiPageTiffPath))
                {
                    Console.WriteLine($"Error: File \"{multiPageTiffPath}\" does not exist.");
                    return;
                }

                // Determine output directory
                string outputDir = Path.GetDirectoryName(multiPageTiffPath) ?? Directory.GetCurrentDirectory();

                // Get total page count
                WorkbookRender render = new WorkbookRender(workbook, options);
                int pageCount = render.PageCount; // Correct property usage

                // Render each page individually
                for (int i = 0; i < pageCount; i++)
                {
                    string pageFileName = Path.Combine(outputDir, $"page_{i + 1}.tiff");
                    render.ToImage(i, pageFileName);
                    Console.WriteLine($"Saved page {i + 1} to \"{pageFileName}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while splitting TIFF: {ex.Message}");
            }
        }
    }
}