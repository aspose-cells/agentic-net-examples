using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace CrossStringSignatureOverlay
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// The program creates a workbook, adds a digital‑signature image at the bottom of each worksheet,
        /// and saves the result as a PDF.
        /// </summary>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Validate input arguments (workbook source, signature image, output)
            // -----------------------------------------------------------------
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: CrossStringSignatureOverlay <input.xlsx> <signature.png> <output.pdf>");
                return;
            }

            string inputWorkbookPath = args[0];
            string signatureImagePath = args[1];
            string outputPdfPath = args[2];

            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found – {inputWorkbookPath}");
                return;
            }

            if (!File.Exists(signatureImagePath))
            {
                Console.WriteLine($"Error: Signature image file not found – {signatureImagePath}");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Load the workbook (Aspose.Cells)
            // -----------------------------------------------------------------
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputWorkbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Add the signature image to each worksheet at the bottom
            // -----------------------------------------------------------------
            try
            {
                const int signatureWidth = 150;   // points (treated as pixels for simplicity)
                const int signatureHeight = 50;   // points
                const int marginBottom = 20;      // points from the bottom edge

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Determine the bottom of the used range
                    int lastRow = sheet.Cells.MaxDataRow;
                    int lastColumn = sheet.Cells.MaxDataColumn;

                    // Add the picture; the Add method returns the picture index
                    int pictureIndex = sheet.Pictures.Add(0, 0, signatureImagePath);
                    Picture pic = sheet.Pictures[pictureIndex];

                    // Set size (properties expect int values)
                    pic.Width = signatureWidth;
                    pic.Height = signatureHeight;

                    // Center horizontally and place near the bottom margin
                    pic.Placement = PlacementType.FreeFloating;

                    // Get the pixel width of the last used column and height of the last used row
                    int columnWidthPx = (int)sheet.Cells.GetColumnWidthPixel(lastColumn);
                    int rowHeightPx = (int)sheet.Cells.GetRowHeightPixel(lastRow);

                    // Calculate position
                    pic.Left = (columnWidthPx - signatureWidth) / 2;
                    pic.Top = rowHeightPx + marginBottom;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to add signature images: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 4. Save the workbook as PDF
            // -----------------------------------------------------------------
            try
            {
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false,
                    Compliance = PdfCompliance.PdfA1b
                };

                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook with signature overlay saved to PDF: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save PDF: {ex.Message}");
            }
        }
    }
}