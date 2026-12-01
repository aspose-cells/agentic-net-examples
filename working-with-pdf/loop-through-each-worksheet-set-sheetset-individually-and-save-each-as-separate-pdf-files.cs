// Title: Save each visible Excel worksheet as an individual PDF using Aspose.Cells SheetSet in C#
// Common Searches: C# Aspose.Cells export only visible sheets to separate PDF files | How to use SheetSet in Aspose.Cells to generate one PDF per worksheet | Aspose.Cells PDFSaveOptions OnePagePerSheet each sheet separate file | Skip hidden worksheets when converting Excel to PDF with Aspose.Cells .NET | Create PDF file name from worksheet name using Aspose.Cells C#
// Tags: Aspose.Cells SheetSet PDF export | export visible worksheets to PDF Aspose.Cells | OnePagePerSheet option Aspose.Cells | skip hidden sheets PDF conversion Aspose.Cells | sanitize worksheet name for PDF file Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SheetSetPdfExport
{
    // The example loads an Excel workbook (or creates a sample one if missing), configures PdfSaveOptions with OnePagePerSheet, iterates through all worksheets, builds a SheetSet containing only the current visible sheet, assigns it to the options, and saves each sheet as an individual PDF file named after the sanitized worksheet name, while hidden sheets are ignored.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook. Change as needed.
            string workbookPath = "input.xlsx";

            // Ensure the Aspose.Cells license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            Workbook workbook;

            if (File.Exists(workbookPath))
            {
                try
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook \"{workbookPath}\" successfully.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook \"{workbookPath}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                // If the file does not exist, create a sample workbook with a few sheets.
                Console.WriteLine($"Workbook \"{workbookPath}\" not found. Creating a sample workbook.");
                workbook = CreateSampleWorkbook();
                try
                {
                    workbook.Save(workbookPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved as \"{workbookPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
                    return;
                }
            }

            // Prepare PDF save options that will be reused.
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Optional: one page per sheet makes the PDF easier to view.
                OnePagePerSheet = true,
                // Optional: set compliance if needed.
                // Compliance = PdfCompliance.PdfA1b
            };

            // Loop through each worksheet, create a SheetSet for that sheet only,
            // and save a separate PDF file named after the worksheet.
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                Worksheet sheet = workbook.Worksheets[i];
                string sheetName = sheet.Name;

                // Skip hidden sheets if you do not want to export them.
                if (!sheet.IsVisible)
                {
                    Console.WriteLine($"Skipping hidden sheet \"{sheetName}\".");
                    continue;
                }

                // Create a SheetSet that contains only the current sheet (by index).
                SheetSet singleSheetSet = new SheetSet(i);

                // Assign the SheetSet to the PDF options.
                pdfOptions.SheetSet = singleSheetSet;

                // Build output file name – ensure it's a valid file name.
                string safeSheetName = MakeFileNameSafe(sheetName);
                string outputPdf = $"{safeSheetName}.pdf";

                try
                {
                    workbook.Save(outputPdf, pdfOptions);
                    Console.WriteLine($"Saved sheet \"{sheetName}\" as PDF \"{outputPdf}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving sheet \"{sheetName}\" to PDF: {ex.Message}");
                }
            }

            Console.WriteLine("Processing completed.");
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();

            // Sheet 1 (default)
            Worksheet ws1 = wb.Worksheets[0];
            ws1.Name = "FirstSheet";
            ws1.Cells["A1"].PutValue("Data in First Sheet");
            ws1.Cells["A2"].PutValue(123);

            // Sheet 2
            Worksheet ws2 = wb.Worksheets.Add("SecondSheet");
            ws2.Cells["A1"].PutValue("Data in Second Sheet");
            ws2.Cells["A2"].PutValue(456);

            // Sheet 3 (hidden)
            Worksheet ws3 = wb.Worksheets.Add("HiddenSheet");
            ws3.IsVisible = false;
            ws3.Cells["A1"].PutValue("You should not see this in PDF");

            return wb;
        }

        /// <summary>
        /// Replaces characters that are invalid in file names with an underscore.
        /// </summary>
        private static string MakeFileNameSafe(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}
