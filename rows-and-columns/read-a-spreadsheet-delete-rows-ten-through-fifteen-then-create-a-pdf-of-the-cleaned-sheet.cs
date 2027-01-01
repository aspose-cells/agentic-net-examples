// Title: C# – Delete rows 10‑15 from an Excel worksheet and export the cleaned sheet to PDF using Aspose.Cells
// Common Searches: Aspose.Cells C# delete rows 10 to 15 from first worksheet | How to remove specific rows in an Excel file and save as PDF with Aspose.Cells .NET | C# code to delete a range of rows in an Excel workbook and convert to PDF | Export modified Excel sheet to PDF after deleting rows using Aspose.Cells | Delete rows by index in Aspose.Cells and generate PDF output
// Tags: Worksheet.Cells.DeleteRows method | Aspose.Cells Excel to PDF conversion | PdfSaveOptions OnePagePerSheet setting | C# remove rows from Excel worksheet | Export modified workbook to PDF Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace DeleteRowsAndConvertToPdf
{
    // The example loads an Excel workbook, deletes rows 10‑15 (zero‑based indices 9‑14) from the first worksheet using Worksheet.Cells.DeleteRows, and then saves the updated workbook as a PDF with PdfSaveOptions (OnePagePerSheet = true). Input and output file paths are supplied via command‑line arguments, and errors are caught and reported.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: DeleteRowsAndConvertToPdf <input_excel_file> <output_pdf_file>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            try
            {
                // Load the workbook from the specified Excel file
                Workbook workbook = new Workbook(inputPath);

                // Ensure there is at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any worksheets.");
                    return;
                }

                // Work with the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Delete rows 10 through 15 (1‑based indexing in Excel UI)
                // Aspose.Cells uses zero‑based indexing, so row 10 is index 9.
                // Total rows to delete = 15 - 10 + 1 = 6.
                int startRowIndex = 9;   // Row 10
                int rowsToDelete = 6;    // Rows 10,11,12,13,14,15

                // Perform the deletion
                worksheet.Cells.DeleteRows(startRowIndex, rowsToDelete);
                Console.WriteLine($"Deleted rows {startRowIndex + 1} through {startRowIndex + rowsToDelete}.");

                // Prepare PDF save options (optional customizations can be added here)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: one page per sheet (useful if the sheet is large)
                    OnePagePerSheet = true
                };

                // Save the modified workbook as a PDF
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"PDF successfully saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
