// Title: How to add a full‑sheet background image to every worksheet and save each sheet as an individual PDF with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells add a background image to a worksheet before converting to PDF | Export each Excel worksheet to a separate PDF file with a background picture using Aspose.Cells | Insert a full‑sheet picture in Aspose.Cells and generate per‑sheet PDFs in .NET | Create a temporary workbook for single‑sheet PDF export with background image in Aspose.Cells | Sanitize worksheet names for PDF file names when saving with Aspose.Cells
// Tags: add picture to worksheet Aspose.Cells | worksheet to PDF conversion Aspose.Cells | full sheet background image Aspose.Cells | single sheet temporary workbook Aspose.Cells | safe PDF file name from worksheet name Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ExcelToPdfWithBackground
{
    // The C# console app validates input paths, loads an Excel workbook, adds a full‑sheet background picture to each worksheet, copies each sheet into a temporary workbook, sanitizes the sheet name for a safe file name, and saves each sheet as an individual PDF in a specified output folder, handling errors throughout.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ExcelToPdfWithBackground <ExcelFilePath> <BackgroundImagePath> [OutputDirectory]");
                return;
            }

            string excelPath = args[0];
            string imagePath = args[1];
            string outputDir = args.Length >= 3
                ? args[2]
                : Path.Combine(Path.GetDirectoryName(excelPath) ?? string.Empty, "PdfOutputs");

            // Verify that the Excel file exists
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                return;
            }

            // Verify that the image file exists
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Background image file not found at '{imagePath}'.");
                return;
            }

            // Ensure output directory exists
            try
            {
                Directory.CreateDirectory(outputDir);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Could not create output directory '{outputDir}'. {ex.Message}");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(excelPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Failed to load workbook. {ex.Message}");
                return;
            }

            // Process each worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                try
                {
                    // Add the background image as a picture that covers the whole sheet
                    using (FileStream imgStream = File.OpenRead(imagePath))
                    {
                        sheet.Shapes.AddPicture(
                            0, 0, // upper‑left row & column
                            sheet.Cells.MaxDisplayRange.RowCount - 1,
                            sheet.Cells.MaxDisplayRange.ColumnCount - 1,
                            imgStream);
                    }

                    // Build a safe PDF file name
                    string safeSheetName = GetSafeFileName(sheet.Name);
                    string pdfPath = Path.Combine(outputDir, $"{safeSheetName}.pdf");

                    // Create a temporary workbook containing only the current sheet
                    Workbook tempWb = new Workbook();
                    tempWb.Worksheets.Clear();

                    // Add a copy of the current sheet by name (compatible with all versions)
                    int copiedIndex = tempWb.Worksheets.AddCopy(sheet.Name);
                    // Remove the default empty sheet if it still exists
                    if (tempWb.Worksheets.Count > 1 && tempWb.Worksheets[0].Name == "Sheet1")
                    {
                        tempWb.Worksheets.RemoveAt(0);
                    }

                    // Save the temporary workbook as PDF
                    tempWb.Save(pdfPath, SaveFormat.Pdf);
                    Console.WriteLine($"Saved PDF for sheet '{sheet.Name}' to '{pdfPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing sheet '{sheet.Name}': {ex.Message}");
                }
            }

            Console.WriteLine("Processing completed.");
        }

        private static string GetSafeFileName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}
