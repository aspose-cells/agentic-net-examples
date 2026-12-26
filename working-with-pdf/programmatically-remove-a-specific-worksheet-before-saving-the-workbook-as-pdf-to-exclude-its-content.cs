using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace RemoveWorksheetAndSavePdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // args[0] - Path to the source Excel file (e.g., "input.xlsx")
            // args[1] - Name of the worksheet to remove (e.g., "SheetToExclude")
            // args[2] - Path for the output PDF file (e.g., "output.pdf")
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: RemoveWorksheetAndSavePdf <inputExcelPath> <worksheetNameToRemove> <outputPdfPath>");
                return;
            }

            string inputExcelPath = args[0];
            string worksheetNameToRemove = args[1];
            string outputPdfPath = args[2];

            // Validate input file
            if (!File.Exists(inputExcelPath))
            {
                Console.WriteLine($"Error: The input file \"{inputExcelPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputExcelPath);

                // Locate the worksheet by name (case‑insensitive)
                int sheetIndex = -1;
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    if (string.Equals(workbook.Worksheets[i].Name, worksheetNameToRemove, StringComparison.OrdinalIgnoreCase))
                    {
                        sheetIndex = i;
                        break;
                    }
                }

                if (sheetIndex == -1)
                {
                    Console.WriteLine($"Warning: Worksheet \"{worksheetNameToRemove}\" not found. No sheet will be removed.");
                }
                else
                {
                    // Remove the identified worksheet
                    workbook.Worksheets.RemoveAt(sheetIndex);
                    Console.WriteLine($"Worksheet \"{worksheetNameToRemove}\" removed (index {sheetIndex}).");
                }

                // Prepare PDF save options (optional – customize as needed)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example option: one page per sheet (keeps remaining sheets separate)
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF successfully saved to \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}