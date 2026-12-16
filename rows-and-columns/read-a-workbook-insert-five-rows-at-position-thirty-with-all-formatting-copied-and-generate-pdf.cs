// Title: C# example: Insert five rows at row 31 with formatting and save the workbook as PDF using Aspose.Cells
// Common Searches: Aspose.Cells C# insert rows at specific index and keep cell styles | How to add rows to an Excel sheet and export to PDF with Aspose.Cells .NET | Insert multiple rows with formatting then convert workbook to PDF using Aspose.Cells | C# code to insert rows at row 31 and generate PDF from an Excel file | Aspose.Cells insert rows and PdfSaveOptions usage example
// Tags: worksheet.cells.insertrows style copy | excel row insertion Aspose.Cells .NET | aspose.cells save workbook to pdf | pdfsaveoptions configuration example | c# command line file parameters Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsInsertRowsAndPdf
{
    // The sample loads an Excel workbook, inserts five rows starting at zero‑based index 30 (Excel row 31) while copying existing formatting, and then saves the modified workbook as a PDF using customizable PdfSaveOptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Default file names – can be overridden by command‑line arguments
            string inputFile = "input.xlsx";
            string outputPdf = "output.pdf";

            if (args.Length > 0)
                inputFile = args[0];
            if (args.Length > 1)
                outputPdf = args[1];

            Console.WriteLine($"Loading workbook from \"{inputFile}\"...");

            try
            {
                // Load the workbook (throws if the file does not exist or is invalid)
                Workbook workbook = new Workbook(inputFile);

                // Work with the first worksheet – adjust if a different sheet is required
                Worksheet worksheet = workbook.Worksheets[0];

                // Insert 5 rows starting at row index 30 (Excel row 31) and copy formatting
                // Parameters: (rowIndex, totalRows, copyStyle)
                worksheet.Cells.InsertRows(30, 5, true);
                Console.WriteLine("Inserted 5 rows at position 30 with formatting copied.");

                // Prepare PDF save options (optional – customize as needed)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example option – one page per sheet; change to true/false as required
                    OnePagePerSheet = false
                };

                // Save the workbook as PDF
                workbook.Save(outputPdf, pdfOptions);
                Console.WriteLine($"Workbook successfully saved as PDF to \"{outputPdf}\".");
            }
            catch (Exception ex)
            {
                // Report any error – do not hide failures
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
