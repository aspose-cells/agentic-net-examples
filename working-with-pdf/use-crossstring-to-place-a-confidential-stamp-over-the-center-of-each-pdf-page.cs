using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfStamp
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file (if it exists). If not, a sample workbook will be created.
            string excelPath = "input.xlsx";
            // Path for the output PDF file.
            string pdfPath = "output.pdf";

            Workbook workbook;

            // Load existing workbook or create a new one with sample data.
            if (File.Exists(excelPath))
            {
                try
                {
                    workbook = new Workbook(excelPath);
                    Console.WriteLine($"Loaded workbook from \"{excelPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleSheet";

                // Populate some sample data.
                ws.Cells["A1"].PutValue("Sample Data");
                ws.Cells["A2"].PutValue("This workbook will be exported to PDF with a \"Confidential\" stamp.");
                ws.Cells["A3"].PutValue(DateTime.Now.ToString());

                Console.WriteLine("Created a new workbook with sample data.");
            }

            // Add a "Confidential" stamp to each worksheet.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                try
                {
                    // Define the size of the stamp (points).
                    const int stampWidth = 400;
                    const int stampHeight = 100;

                    // Add a rectangle shape that will hold the stamp text.
                    Shape stamp = sheet.Shapes.AddShape(
                        MsoDrawingType.Rectangle,
                        0, 0, 0, 0,
                        stampWidth, stampHeight);

                    // Set the stamp text.
                    stamp.Text = "CONFIDENTIAL";

                    // Configure visual appearance.
                    stamp.Font.Size = 72;                     // large font
                    stamp.Font.Color = Color.Red;            // red color
                    stamp.Font.IsBold = true;
                    stamp.Font.IsItalic = true;
                    stamp.RotationAngle = -45;                // diagonal
                    stamp.Placement = PlacementType.FreeFloating;

                    // Approximate PDF page size (A4) in points.
                    const double pageWidth = 595;
                    const double pageHeight = 842;

                    // Center the stamp.
                    int left = (int)((pageWidth - stampWidth) / 2);
                    int top = (int)((pageHeight - stampHeight) / 2);
                    stamp.Left = left;
                    stamp.Top = top;

                    Console.WriteLine($"Added \"Confidential\" stamp to worksheet \"{sheet.Name}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to add stamp to worksheet \"{sheet.Name}\": {ex.Message}");
                }
            }

            // Prepare PDF save options.
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true,               // each worksheet becomes a separate PDF page
                Compliance = PdfCompliance.PdfA1b     // optional: PDF/A compliance
            };

            try
            {
                // Save the workbook as PDF with the stamp.
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully to \"{pdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving PDF: {ex.Message}");
            }
        }
    }
}