// Title: Create a PNG thumbnail gallery of Excel worksheet pages using Aspose.Cells SheetRender in C#
// Common Searches: C# how to render each Excel worksheet page to PNG and combine them into a thumbnail gallery with Aspose.Cells | Aspose.Cells SheetRender generate low‑resolution thumbnails for Excel sheet pages in .NET | generate preview gallery of Excel pages as PNG thumbnails using Aspose.Cells in C# | extract page images from an Excel workbook and assemble them into a single gallery image with Aspose.Cells | C# code to save Excel worksheet pages as PNG and build a thumbnail grid using Aspose.Cells
// Tags: SheetRender export pages to PNG | Aspose.Cells generate low‑dpi thumbnails | add picture objects to worksheet cells | create image grid layout in Excel workbook | ImageOrPrintOptions set DPI for rendering | batch render Excel pages as images

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace WorkbookTiffThumbnailGallery
{
    // The sample validates input paths, loads an Excel workbook, uses SheetRender with high‑ and low‑resolution ImageOrPrintOptions to save each worksheet page as a full‑size PNG and a thumbnail PNG, then collects the thumbnails, creates a new workbook, adjusts column widths and row heights, inserts each thumbnail into cells, and finally renders the sheet to a single PNG thumbnail gallery.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Validate and prepare input / output locations
                // -----------------------------------------------------------------
                string workbookPath = "SampleWorkbook.xlsx";          // <-- change to your workbook file
                string pagesFolder = "ExtractedPages";               // folder for full‑size page images
                string thumbsFolder = "Thumbnails";                  // folder for thumbnail images
                string galleryPath = "ThumbnailGallery.png";         // final gallery image

                // Verify the input workbook exists
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Workbook file not found: {workbookPath}");
                    return;
                }

                // Ensure output directories exist
                Directory.CreateDirectory(pagesFolder);
                Directory.CreateDirectory(thumbsFolder);

                // -----------------------------------------------------------------
                // 2. Load workbook and render each page to PNG (full size)
                // -----------------------------------------------------------------
                Workbook wb = new Workbook(workbookPath);
                Worksheet sheet = wb.Worksheets[0];

                // Options for full‑size rendering
                ImageOrPrintOptions fullSizeOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                SheetRender fullRender = new SheetRender(sheet, fullSizeOptions);
                int pageCount = fullRender.PageCount;
                Console.WriteLine($"Worksheet contains {pageCount} page(s).");

                // Options for thumbnail rendering (lower resolution)
                ImageOrPrintOptions thumbOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    HorizontalResolution = 96,
                    VerticalResolution = 96
                };

                SheetRender thumbRender = new SheetRender(sheet, thumbOptions);

                for (int i = 0; i < pageCount; i++)
                {
                    // Save full‑size page
                    string pagePath = Path.Combine(pagesFolder, $"Page_{i + 1}.png");
                    fullRender.ToImage(i, pagePath);
                    Console.WriteLine($"Saved page image: {pagePath}");

                    // Save thumbnail page
                    string thumbPath = Path.Combine(thumbsFolder, $"Thumb_{i + 1}.png");
                    thumbRender.ToImage(i, thumbPath);
                    Console.WriteLine($"Saved thumbnail: {thumbPath}");
                }

                // -----------------------------------------------------------------
                // 3. Assemble thumbnails into a gallery image using a new workbook
                // -----------------------------------------------------------------
                string[] thumbFiles = Directory.GetFiles(thumbsFolder, "Thumb_*.png");
                if (thumbFiles.Length == 0)
                {
                    Console.WriteLine("No thumbnails found – aborting gallery creation.");
                    return;
                }

                const int columns = 3;
                int rows = (int)Math.Ceiling(thumbFiles.Length / (double)columns);

                // Create a workbook to hold the gallery
                Workbook galleryWb = new Workbook();
                Worksheet gallerySheet = galleryWb.Worksheets[0];
                gallerySheet.Name = "Gallery";

                // Set column widths and row heights to accommodate thumbnails (approx. 200px)
                double columnWidth = 30; // Approx. 200 pixels
                double rowHeight = 150;  // Approx. 150 pixels

                for (int c = 0; c < columns; c++)
                {
                    gallerySheet.Cells.SetColumnWidth(c, columnWidth);
                }

                for (int r = 0; r < rows; r++)
                {
                    gallerySheet.Cells.SetRowHeight(r, rowHeight);
                }

                // Insert each thumbnail picture into the appropriate cell
                for (int index = 0; index < thumbFiles.Length; index++)
                {
                    int col = index % columns;
                    int row = index / columns;
                    string thumbFile = thumbFiles[index];

                    // Add picture anchored to the cell (row, column)
                    gallerySheet.Pictures.Add(row, col, thumbFile);
                }

                // Render the gallery sheet to a PNG image
                ImageOrPrintOptions galleryOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                SheetRender galleryRender = new SheetRender(gallerySheet, galleryOptions);
                galleryRender.ToImage(0, galleryPath);
                Console.WriteLine($"Thumbnail gallery saved to: {galleryPath}");

                Console.WriteLine("Process completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
