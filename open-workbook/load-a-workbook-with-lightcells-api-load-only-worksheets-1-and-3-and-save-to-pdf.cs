// Title: Load only the first and third worksheets with Aspose.Cells LightCells API and save them as a PDF in C#
// Common Searches: C# Aspose.Cells load specific worksheets and export to PDF | How to save selected Excel sheets (sheet 1 and 3) as PDF using LightCells API | Aspose.Cells PdfSaveOptions SheetSet example for .NET | Export only certain worksheets to PDF with Aspose.Cells in C# | Load workbook with LightCells and generate PDF for chosen sheets
// Tags: Aspose.Cells LightCells worksheet selection | PdfSaveOptions SheetSet usage | C# convert selected worksheets to PDF | load workbook with LightCells API | save specific sheets as PDF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace LightCellsLoadAndSavePdf
{
    // The example verifies the input XLSX file, loads the workbook using Aspose.Cells, configures PdfSaveOptions with a SheetSet that includes the first and third worksheets (indexes 0 and 2), and saves those sheets to a PDF file, handling any errors that may occur.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "output.pdf";

            try
            {
                // Verify that the input file exists
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
                    return;
                }

                // Load the workbook (full load; LightCellsDataProvider is not required for sheet selection)
                Workbook workbook = new Workbook(inputFile);
                Console.WriteLine("Workbook loaded successfully.");
                Console.WriteLine($"Total sheets in workbook: {workbook.Worksheets.Count}");

                // Prepare PDF save options and specify the sheets to include (indexes 0 and 2 -> first and third sheets)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    SheetSet = new SheetSet(new int[] { 0, 2 })
                };

                // Save the selected sheets to PDF
                workbook.Save(outputFile, pdfOptions);
                Console.WriteLine($"PDF saved successfully to \"{outputFile}\" (sheets 1 and 3).");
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
