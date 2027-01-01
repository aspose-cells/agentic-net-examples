// Title: C# – Convert Excel workbook to PDF with right‑to‑left (RTL) layout for Arabic using Aspose.Cells
// Common Searches: how to export an Excel file to PDF with right-to-left direction in C# using Aspose.Cells | Aspose.Cells C# set DisplayRightToLeft for worksheets before saving as PDF | convert multiple worksheets to a single PDF page with RTL Arabic support in Aspose.Cells | C# PdfSaveOptions OnePagePerSheet false example for Excel to PDF conversion | save Excel workbook as PDF with Arabic RTL layout using Aspose.Cells library
// Tags: DisplayRightToLeft worksheet property Aspose.Cells | PdfSaveOptions OnePagePerSheet false C# | Arabic RTL PDF generation Aspose.Cells | convert Excel workbook to single PDF page C# | Aspose.Cells multi‑sheet PDF export settings

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfRtl
{
    // The example loads an Excel workbook, enables the DisplayRightToLeft property on each worksheet for Arabic RTL rendering, configures PdfSaveOptions with OnePagePerSheet set to false to place all sheets on a single PDF page, ensures the output folder exists, and saves the result as a PDF using Aspose.Cells.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files.
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Set right‑to‑left display direction for each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    sheet.DisplayRightToLeft = true;
                }

                // Create PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // One page per worksheet (set to false to allow multiple sheets on one page).
                    OnePagePerSheet = false
                };

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF.
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook successfully converted to PDF with RTL direction.\nInput:  {inputPath}\nOutput: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.Error.WriteLine("An error occurred while converting the workbook to PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
