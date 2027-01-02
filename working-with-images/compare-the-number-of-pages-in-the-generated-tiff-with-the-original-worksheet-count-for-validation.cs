using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsTiffPageValidation
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input workbook path
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputTiffPath = "output.tiff";

            Workbook workbook = null;

            try
            {
                // Load existing workbook or create a sample one if it does not exist
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Input file not found. Created sample workbook at \"{inputPath}\".");
                }

                int worksheetCount = workbook.Worksheets.Count;
                Console.WriteLine($"Workbook contains {worksheetCount} worksheet(s).");

                // Configure image/print options for TIFF rendering
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,                 // Aspose.Cells.Drawing.ImageType
                    TiffCompression = TiffCompression.CompressionLZW,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    AllColumnsInOnePagePerSheet = false         // each worksheet on a separate page
                };

                // Render the entire workbook to a multi‑page TIFF
                WorkbookRender renderer = new WorkbookRender(workbook, options);
                renderer.ToImage(outputTiffPath);
                Console.WriteLine($"Workbook rendered to TIFF file \"{outputTiffPath}\".");

                // Use WorkbookPrintingPreview to obtain the page count of the rendered TIFF
                int tiffPageCount = GetRenderedTiffPageCount(workbook, options);
                Console.WriteLine($"Generated TIFF contains {tiffPageCount} page(s).");

                // Validation: compare worksheet count with TIFF page count
                if (worksheetCount == tiffPageCount)
                {
                    Console.WriteLine("Validation succeeded: TIFF page count matches worksheet count.");
                }
                else
                {
                    Console.WriteLine("Validation failed: TIFF page count does NOT match worksheet count.");
                    Console.WriteLine($"Difference: Worksheets = {worksheetCount}, TIFF pages = {tiffPageCount}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook with three worksheets and some data.
        /// </summary>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();

            // Worksheet 1
            Worksheet ws1 = wb.Worksheets[0];
            ws1.Name = "Sheet1";
            ws1.Cells["A1"].PutValue("Sheet 1 - Row 1");
            ws1.Cells["A2"].PutValue("Sheet 1 - Row 2");

            // Worksheet 2
            Worksheet ws2 = wb.Worksheets.Add("Sheet2");
            ws2.Cells["B1"].PutValue("Sheet 2 - Data");
            ws2.Cells["B2"].PutValue(DateTime.Now);

            // Worksheet 3
            Worksheet ws3 = wb.Worksheets.Add("Sheet3");
            for (int i = 0; i < 50; i++)
            {
                ws3.Cells[i, 0].PutValue($"Row {i + 1}");
                ws3.Cells[i, 1].PutValue(i * 10);
            }

            return wb;
        }

        /// <summary>
        /// Returns the number of pages that would be generated for the given workbook
        /// using the specified ImageOrPrintOptions (i.e., the TIFF page count).
        /// </summary>
        private static int GetRenderedTiffPageCount(Workbook workbook, ImageOrPrintOptions options)
        {
            try
            {
                // WorkbookPrintingPreview evaluates the total page count without needing System.Drawing
                WorkbookPrintingPreview preview = new WorkbookPrintingPreview(workbook, options);
                return preview.EvaluatedPageCount;
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to evaluate TIFF page count:");
                Console.WriteLine(ex.Message);
                return -1;
            }
        }
    }
}