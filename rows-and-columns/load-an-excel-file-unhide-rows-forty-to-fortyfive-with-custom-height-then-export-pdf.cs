// Title: How to unhide rows 40‑45, set a custom height, and save the worksheet as a PDF with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# unhide rows 40 to 45 and set row height before exporting to PDF | set custom row height for specific rows using Aspose.Cells .NET | export Excel worksheet to PDF with one page per sheet using PdfSaveOptions in C# | how to change row visibility and height in Aspose.Cells and generate PDF/A‑1b file | C# code to unhide hidden rows and convert Excel to PDF with Aspose.Cells
// Tags: unhide rows Aspose.Cells C# | set row height Aspose.Cells | PdfSaveOptions OnePagePerSheet Aspose.Cells | export worksheet to PDF Aspose.Cells | PDF/A-1b compliance Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads an Excel workbook, unhides rows 40‑45, sets each row's height to 20 points, configures PDF save options (one page per sheet and PDF/A‑1b compliance), and saves the worksheet as a PDF file using Aspose.Cells for .NET.
class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPdfPath = "output.pdf";

        // Verify that the input Excel file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The input file \"{inputPath}\" was not found.");
            return;
        }

        try
        {
            // Load the workbook from the specified Excel file
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (you can change the index or name as needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Unhide rows 40 to 45 (Excel rows are 1‑based, Aspose.Cells rows are 0‑based)
            // Set a custom height of 20 points for each row
            for (int rowIndex = 39; rowIndex <= 44; rowIndex++) // 39 = row 40, 44 = row 45
            {
                // Ensure the row exists in the collection; Aspose.Cells creates rows on demand
                Row row = worksheet.Cells.Rows[rowIndex];
                row.IsHidden = false;   // Unhide the row
                row.Height = 20;        // Set custom height (points)
            }

            // Prepare PDF save options (optional customizations)
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true,          // Example option: one PDF page per worksheet
                Compliance = PdfCompliance.PdfA1b // Example option: PDF/A‑1b compliance
            };

            // Save the workbook as a PDF using the defined options
            workbook.Save(outputPdfPath, pdfOptions);

            Console.WriteLine($"PDF successfully created at \"{outputPdfPath}\".");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
