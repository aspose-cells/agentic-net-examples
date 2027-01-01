// Title: C# – Load only worksheets 0 and 2 with Aspose.Cells LoadOptions and save each as a separate PDF
// Common Searches: Aspose.Cells C# load workbook and export only sheet index 0 to PDF | How to save selected worksheets as individual PDF files using Aspose.Cells in .NET | Using LoadOptions and PdfSaveOptions SheetSet to convert specific Excel sheets to PDF in C# | C# example for exporting multiple specific sheets from an XLSX to separate PDFs with Aspose.Cells | Aspose.Cells selective sheet export PDF C# LoadFormat Xlsx code sample
// Tags: LoadOptions for selective worksheet loading | PdfSaveOptions SheetSet for single-sheet PDF export | C# Aspose.Cells export chosen sheets to PDF | convert specific Excel sheet indexes to PDF | Aspose.Cells partial workbook to PDF

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsLoadSpecificSheetsToPdf
{
    // The sample loads an XLSX workbook using Aspose.Cells LoadOptions, checks for worksheets at indexes 0 and 2, and for each valid index creates a PdfSaveOptions with a SheetSet that contains only that sheet. Each selected worksheet is then saved as an individual PDF file named "Sheet_{index}.pdf", with error handling for missing files and out‑of‑range indexes.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook. Adjust the file name/path as needed.
            const string inputFile = "input.xlsx";

            // Verify that the input file exists.
            if (!System.IO.File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
                return;
            }

            try
            {
                // Create LoadOptions. Here we explicitly set the format to Xlsx,
                // but you can adjust the format based on your source file type.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);

                // Load the workbook using the specified LoadOptions.
                Workbook workbook = new Workbook(inputFile, loadOptions);
                Console.WriteLine($"Workbook loaded successfully. Total sheets: {workbook.Worksheets.Count}");

                // Define the indexes of the worksheets we want to export.
                int[] targetSheetIndexes = { 0, 2 };

                foreach (int sheetIndex in targetSheetIndexes)
                {
                    // Validate the sheet index.
                    if (sheetIndex < 0 || sheetIndex >= workbook.Worksheets.Count)
                    {
                        Console.WriteLine($"Warning: Sheet index {sheetIndex} is out of range. Skipping.");
                        continue;
                    }

                    // Prepare PDF save options with a SheetSet that includes only the current sheet.
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        // SheetSet constructor that accepts an array of zero‑based sheet indexes.
                        SheetSet = new SheetSet(new int[] { sheetIndex })
                    };

                    // Define the output PDF file name.
                    string outputPdf = $"Sheet_{sheetIndex}.pdf";

                    // Save the selected sheet to PDF.
                    workbook.Save(outputPdf, pdfOptions);
                    Console.WriteLine($"Sheet {sheetIndex} saved to \"{outputPdf}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
