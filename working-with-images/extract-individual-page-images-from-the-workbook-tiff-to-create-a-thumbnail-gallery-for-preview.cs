using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing; // Needed for ImageType enum

namespace WorkbookTiffThumbnailGallery
{
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // Configuration – adjust these paths as needed
            // ------------------------------------------------------------
            string workbookPath = "Sample.xlsx";               // Input Excel workbook
            string outputFolder = "Thumbnails";                // Folder for individual thumbnails
            int thumbWidth = 200;                              // Desired thumbnail width (pixels)
            int thumbHeight = 200;                             // Desired thumbnail height (pixels)
            // ------------------------------------------------------------

            try
            {
                // Verify that the input workbook exists
                if (!File.Exists(workbookPath))
                {
                    Console.Error.WriteLine($"Input workbook not found: {workbookPath}");
                    return;
                }

                // Ensure output folder exists
                Directory.CreateDirectory(outputFolder);

                // Load the workbook
                Workbook wb = new Workbook(workbookPath);

                // Configure image options for PNG thumbnails
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png // Use Aspose.Cells.Drawing.ImageType
                };
                // Set the desired thumbnail size while preserving aspect ratio
                imgOptions.SetDesiredSize(thumbWidth, thumbHeight, true);

                // Create a renderer for the entire workbook
                WorkbookRender wbRender = new WorkbookRender(wb, imgOptions);
                int pageCount = wbRender.PageCount;
                Console.WriteLine($"Workbook contains {pageCount} page(s).");

                // Render each page as an individual PNG thumbnail
                for (int i = 0; i < pageCount; i++)
                {
                    string thumbPath = Path.Combine(outputFolder, $"thumb_page_{i + 1}.png");
                    wbRender.ToImage(i, thumbPath);
                    Console.WriteLine($"Saved thumbnail: {thumbPath}");
                }

                // (Optional) Build a simple gallery image that tiles all thumbnails
                // This step is omitted to avoid System.Drawing dependencies.
                // You can implement gallery creation using a suitable imaging library if needed.
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}