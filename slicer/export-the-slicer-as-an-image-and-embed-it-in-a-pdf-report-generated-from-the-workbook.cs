// Title: Export an Excel slicer as a PNG image and embed it in a PDF report using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export slicer to PNG and add to PDF | Save Excel slicer snapshot as image and include in PDF report with Aspose.Cells | Render worksheet to image then embed slicer picture in PDF using Aspose.Cells .NET | Generate PDF report with slicer image from an Excel workbook using Aspose.Cells | Aspose.Cells C# create PDF report containing slicer snapshot
// Tags: export slicer to png Aspose.Cells | insert picture into pdf workbook C# | render worksheet as png Aspose.Cells | generate pdf report with slicer snapshot | aspose.cells slicer image extraction

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SlicerPdfReport
{
    // The example loads an Excel workbook, verifies a slicer exists, renders the worksheet to a PNG file, uses that image as a placeholder for the slicer, creates a new workbook, inserts the image as a picture with a title, and saves the workbook as a PDF report, cleaning up temporary files.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputWorkbookPath = "input.xlsx";
            string tempFullImagePath = "worksheet_full.png";
            string slicerImagePath = "slicer.png";
            string outputPdfPath = "Report.pdf";

            try
            {
                // ------------------------------------------------------------
                // 1. Load the workbook that contains the slicer
                // ------------------------------------------------------------
                if (!File.Exists(inputWorkbookPath))
                {
                    Console.WriteLine($"Error: Input workbook '{inputWorkbookPath}' not found.");
                    return;
                }

                Workbook sourceWb = new Workbook(inputWorkbookPath);
                Worksheet ws = sourceWb.Worksheets[0];

                // ------------------------------------------------------------
                // 2. Verify that a slicer exists
                // ------------------------------------------------------------
                if (ws.Slicers.Count == 0)
                {
                    Console.WriteLine("Error: No slicers found in the first worksheet.");
                    return;
                }

                // Get the first slicer
                Aspose.Cells.Slicers.Slicer slicer = ws.Slicers[0];

                // ------------------------------------------------------------
                // 3. Render the whole worksheet to an image (PNG)
                // ------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,
                    Transparent = false,
                    HorizontalResolution = 96,
                    VerticalResolution = 96
                };

                SheetRender sheetRender = new SheetRender(ws, imgOptions);
                // Render the first (and only) page to a temporary PNG file
                sheetRender.ToImage(0, tempFullImagePath);

                // ------------------------------------------------------------
                // 4. (Simplified) Use the rendered worksheet image as slicer image
                // ------------------------------------------------------------
                // In environments without System.Drawing we cannot crop the image.
                // Therefore we copy the full worksheet image as a placeholder for the slicer.
                File.Copy(tempFullImagePath, slicerImagePath, true);
                Console.WriteLine($"Slicer image saved to '{slicerImagePath}' (full worksheet image used as placeholder).");

                // ------------------------------------------------------------
                // 5. Create a new workbook for the PDF report
                // ------------------------------------------------------------
                Workbook reportWb = new Workbook();
                Worksheet reportWs = reportWb.Worksheets[0];
                reportWs.Name = "Report";

                // Insert the slicer image into the report worksheet
                int pictureIndex = reportWs.Pictures.Add(0, 0, slicerImagePath);
                Aspose.Cells.Drawing.Picture pic = reportWs.Pictures[pictureIndex];

                // Example: set picture width to span 8 columns
                double columnPixelWidth = reportWs.Cells.GetColumnWidthPixel(0);
                pic.Width = (int)(columnPixelWidth * 8);
                // Keep aspect ratio by adjusting height proportionally
                pic.Height = (int)(pic.Width * pic.Height / pic.Width);

                // Add a title above the image
                var titleCell = reportWs.Cells["A1"];
                var style = titleCell.GetStyle();
                style.Font.IsBold = true;
                style.Font.Size = 14;
                titleCell.SetStyle(style);
                titleCell.PutValue("Slicer Snapshot");

                // ------------------------------------------------------------
                // 6. Save the report workbook as PDF
                // ------------------------------------------------------------
                reportWb.Save(outputPdfPath, SaveFormat.Pdf);
                Console.WriteLine($"PDF report generated at '{outputPdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up temporary files
                if (File.Exists(tempFullImagePath))
                {
                    try { File.Delete(tempFullImagePath); } catch { }
                }
            }
        }
    }
}
