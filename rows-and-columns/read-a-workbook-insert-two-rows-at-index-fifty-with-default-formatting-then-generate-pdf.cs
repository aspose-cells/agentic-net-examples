// Title: C# – Insert two rows at row index 50 in an Excel worksheet and export the workbook to PDF using Aspose.Cells
// Common Searches: Aspose.Cells C# insert rows at row 51 then save workbook as PDF | how to add multiple rows at a specific index in an Excel file with Aspose.Cells for .NET | convert modified Excel workbook to PDF after inserting rows using Aspose.Cells | C# example for Worksheet.Cells.InsertRows followed by PDF export with Aspose.Cells | Aspose.Cells insert rows preserving default style and generate PDF
// Tags: Worksheet.Cells.InsertRows usage | Aspose.Cells default row formatting | Excel to PDF conversion Aspose.Cells | add rows at index Aspose.Cells | save workbook as PDF C# Aspose.Cells

using System;
using Aspose.Cells;

namespace InsertRowsAndConvertToPdf
{
    // The sample loads an Excel workbook, inserts two rows at zero‑based index 50 on the first worksheet while retaining the worksheet's default formatting, and then saves the updated workbook as a PDF file, with error handling for any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputPath);

                // Get the first worksheet (index 0). Change the index if you need a different sheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Insert two rows at row index 50 (zero‑based). The inserted rows inherit the default style of the worksheet.
                // If the worksheet has fewer than 51 rows, Aspose.Cells will automatically expand the sheet.
                worksheet.Cells.InsertRows(50, 2);

                // Save the modified workbook as a PDF file.
                workbook.Save(outputPath, SaveFormat.Pdf);

                Console.WriteLine($"Successfully inserted rows and saved PDF to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
