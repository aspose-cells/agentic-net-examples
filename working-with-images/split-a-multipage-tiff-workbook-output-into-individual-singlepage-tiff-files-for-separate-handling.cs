using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;   // For ImageType enum

namespace SplitTiffExample
{
    class Program
    {
        /// <summary>
        /// Splits a multi‑page TIFF generated from an Excel workbook into separate single‑page TIFF files.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the source Excel workbook (e.g., "sample.xlsx").
        /// args[1] - Path where the combined multi‑page TIFF will be saved (e.g., "combined.tiff").
        /// args[2] - Folder where the split single‑page TIFF files will be written (e.g., "output").
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: SplitTiffExample <excelFilePath> <combinedTiffPath> <outputFolder>");
                return;
            }

            string excelPath = args[0];
            string combinedTiffPath = args[1];
            string outputFolder = args[2];

            try
            {
                // -----------------------------------------------------------------
                // Validate input files/folders
                // -----------------------------------------------------------------
                if (!File.Exists(excelPath))
                    throw new FileNotFoundException("Excel file not found.", excelPath);

                string combinedDir = Path.GetDirectoryName(combinedTiffPath);
                if (string.IsNullOrEmpty(combinedDir))
                    combinedDir = Directory.GetCurrentDirectory();

                if (!Directory.Exists(combinedDir))
                    Directory.CreateDirectory(combinedDir);

                if (!Directory.Exists(outputFolder))
                    Directory.CreateDirectory(outputFolder);

                // -----------------------------------------------------------------
                // 1. Load the workbook
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(excelPath);

                // -----------------------------------------------------------------
                // 2. Render the entire workbook to a multi‑page TIFF
                // -----------------------------------------------------------------
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,                 // Use Aspose.Cells.Drawing.ImageType
                    TiffCompression = TiffCompression.CompressionLZW,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                WorkbookRender wbRender = new WorkbookRender(workbook, renderOptions);
                wbRender.ToImage(combinedTiffPath);
                Console.WriteLine($"Combined multi‑page TIFF saved to: {combinedTiffPath}");

                // -----------------------------------------------------------------
                // 3. Split the multi‑page TIFF into single‑page TIFF files
                //    (Using WorkbookRender to render each page individually, avoiding System.Drawing)
                // -----------------------------------------------------------------
                int pageCount = wbRender.PageCount;
                Console.WriteLine($"Workbook contains {pageCount} page(s) to split.");

                for (int i = 0; i < pageCount; i++)
                {
                    string singlePagePath = Path.Combine(outputFolder, $"Page_{i + 1}.tiff");
                    // Render the i‑th page directly to a TIFF file
                    wbRender.ToImage(i, singlePagePath);
                    Console.WriteLine($"Saved page {i + 1} to: {singlePagePath}");
                }

                Console.WriteLine("All pages have been successfully split.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}