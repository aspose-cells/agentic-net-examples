// Title: Convert an Excel workbook to PDF without including cell comments using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert Excel file to PDF while ignoring cell comments | How to remove all worksheet comments before saving workbook as PDF in .NET | C# code to clear Excel comments and export to PDF with Aspose.Cells | PdfSaveOptions settings to exclude comments during Excel to PDF conversion | Command line tool to convert .xlsx to .pdf without comments using Aspose.Cells
// Tags: Aspose.Cells workbook to PDF conversion | clear worksheet comments Aspose.Cells | PdfSaveOptions exclude cell comments | Excel to PDF export without comments .NET | remove Excel comments programmatically C# | Aspose.Cells PDF conversion settings

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfWithoutComments
{
    // The example loads an Excel workbook with Aspose.Cells, clears all comments from each worksheet, configures PdfSaveOptions (OnePagePerSheet = false), and saves the workbook as a PDF, handling errors and command‑line arguments.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: WorkbookToPdfWithoutComments <input.xlsx> <output.pdf>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Ensure the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Remove all cell comments to ensure they are not included in the PDF
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    sheet.Comments.Clear();
                }

                // Configure PDF save options (exclude comments already handled)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false
                };

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook \"{inputPath}\" successfully converted to PDF without comments at \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
