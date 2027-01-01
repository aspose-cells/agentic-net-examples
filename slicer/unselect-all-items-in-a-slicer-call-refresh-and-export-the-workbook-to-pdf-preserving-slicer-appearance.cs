// Title: Clear all slicer selections, refresh the workbook, and export to PDF while preserving slicer appearance using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# clear all slicer selections before exporting to PDF | How to refresh pivot tables after changing slicer items with Aspose.Cells .NET | Export Excel workbook to PDF with slicer graphics preserved using Aspose.Cells | Programmatically unselect slicer items in a workbook with Aspose.Cells for .NET
// Tags: slicer selection clearing Aspose.Cells | Workbook.RefreshAll after slicer change | preserve slicer graphics in PDF export | SlicerCacheItem.Selected manipulation C# | Aspose.Cells PDF export with slicer visuals

using System;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Rendering;

namespace SlicerPdfExportDemo
{
    // The example loads an Excel workbook, iterates through each worksheet's slicers, sets every SlicerCacheItem.Selected flag to false to clear selections, calls Workbook.RefreshAll() to update pivots and data connections, and then saves the workbook as a PDF using PdfSaveOptions that retain the slicer graphics.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook that contains at least one slicer.
            // Adjust the file name as needed; the file must exist in the same folder as the executable
            // or provide a full path.
            const string inputFile = "InputWithSlicer.xlsx";
            const string outputPdf = "UnselectedSlicer.pdf";

            if (!System.IO.File.Exists(inputFile))
            {
                Console.WriteLine($"Error: The file \"{inputFile}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);

                // Iterate through all worksheets and their slicers.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // The Slicers property gives access to the collection of slicers on the worksheet.
                    foreach (Slicer slicer in sheet.Slicers)
                    {
                        // Obtain the cache that holds the slicer items.
                        SlicerCache cache = slicer.SlicerCache;

                        // Unselect every item in the slicer.
                        foreach (SlicerCacheItem item in cache.SlicerCacheItems)
                        {
                            item.Selected = false;
                        }

                        Console.WriteLine($"All items in slicer \"{slicer.Name}\" on sheet \"{sheet.Name}\" have been unselected.");
                    }
                }

                // Refresh all pivot tables / data connections so that the workbook reflects the new slicer state.
                // Workbook.RefreshAll() refreshes pivot caches, tables, and charts.
                workbook.RefreshAll();

                // Prepare PDF save options. The default options already keep slicer graphics.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: one page per worksheet (optional)
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF.
                workbook.Save(outputPdf, pdfOptions);

                Console.WriteLine($"Workbook has been saved to PDF file \"{outputPdf}\" with slicer appearance preserved.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
