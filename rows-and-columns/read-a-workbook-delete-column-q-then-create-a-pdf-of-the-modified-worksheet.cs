// Title: C# example: Delete column Q from an Excel worksheet and save as PDF using Aspose.Cells
// Common Searches: how to remove column Q from an Excel file using Aspose.Cells in C# | Aspose.Cells C# delete a column and export worksheet to PDF | C# code to delete a specific column before converting Excel to PDF with Aspose.Cells | save modified Excel worksheet as PDF after column deletion using Aspose.Cells .NET
// Tags: delete column Aspose.Cells C# | column removal worksheet Aspose.Cells | pdf conversion after column deletion Aspose.Cells | PdfSaveOptions OnePagePerSheet setting | modify Excel workbook before PDF export Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The sample loads an Excel workbook, deletes column Q (index 16) from the first worksheet, configures PdfSaveOptions to place each sheet on a single page, and saves the updated workbook as a PDF with the same base filename.
class Program
{
    static void Main(string[] args)
    {
        // Determine input workbook path
        string inputPath;
        if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
        {
            inputPath = args[0];
        }
        else
        {
            // Default file name – adjust as needed
            inputPath = "input.xlsx";
        }

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        // Prepare output PDF path
        string outputPdfPath = Path.ChangeExtension(inputPath, ".pdf");

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Ensure there is at least one worksheet
            if (workbook.Worksheets.Count == 0)
            {
                Console.Error.WriteLine("Error: The workbook contains no worksheets.");
                return;
            }

            // Work with the first worksheet (index 0)
            Worksheet worksheet = workbook.Worksheets[0];

            // Column Q is the 17th column (zero‑based index 16)
            const int columnQIndex = 16;

            // Delete column Q
            worksheet.Cells.DeleteColumn(columnQIndex);
            Console.WriteLine($"Column Q (index {columnQIndex}) deleted successfully.");

            // Configure PDF save options (optional customisation)
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Example option: one page per sheet
                OnePagePerSheet = true
            };

            // Save the modified workbook as PDF
            workbook.Save(outputPdfPath, pdfOptions);
            Console.WriteLine($"PDF created successfully at \"{outputPdfPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An exception occurred: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
