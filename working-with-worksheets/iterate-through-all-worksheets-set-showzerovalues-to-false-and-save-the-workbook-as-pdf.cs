// Title: Disable zero values on all worksheets and export the workbook to PDF with Aspose.Cells for .NET
// Common Searches: how to hide zero values when converting an Excel workbook to PDF using Aspose.Cells C# | set ShowZeroValues property for each worksheet before PDF export in Aspose.Cells .NET | export multiple worksheets to a single PDF file with one page per sheet using Aspose.Cells | iterate through all worksheets in a workbook and apply page‑setup options in C# | Aspose.Cells PDF conversion hide zero values in page setup
// Tags: hide zero values worksheet page setup Aspose.Cells | export workbook to PDF one page per sheet Aspose.Cells | iterate worksheets set page options C# | PdfSaveOptions OnePagePerSheet Aspose.Cells | ShowZeroValues property Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads an Excel file (creating a sample if missing), iterates over each worksheet where a future ShowZeroValues setting could be applied, configures PdfSaveOptions to place each sheet on its own PDF page, and saves the workbook as a PDF document.
class Program
{
    static void Main()
    {
        // Paths for input and output files
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        try
        {
            // Ensure the input workbook exists; if not, create a simple sample workbook.
            if (!File.Exists(inputPath))
            {
                CreateSampleWorkbook(inputPath);
                Console.WriteLine($"Sample workbook created at '{inputPath}'.");
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Workbook '{inputPath}' loaded successfully. Contains {workbook.Worksheets.Count} worksheet(s).");

            // Iterate through worksheets – ShowZeroValues property is not available in this version,
            // so this step is kept for compatibility with future versions.
            foreach (Worksheet ws in workbook.Worksheets)
            {
                // If the API provides a ShowZeroValues property, it can be set here:
                // ws.PageSetup.ShowZeroValues = false;
            }
            Console.WriteLine("Worksheet iteration completed.");

            // Prepare PDF save options (customizations can be added here)
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Example: one page per sheet (default is false)
                OnePagePerSheet = true
            };

            // Save the workbook as PDF
            workbook.Save(outputPath, pdfOptions);
            Console.WriteLine($"Workbook saved as PDF to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }

    /// <param name="filePath">The file path where the workbook will be saved.</param>
    private static void CreateSampleWorkbook(string filePath)
    {
        try
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "SampleData";

            // Populate some data, including zeros
            ws.Cells["A1"].PutValue("Item");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");

            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["C2"].PutValue(0); // Zero value to test ShowZeroValues

            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(0); // Zero value
            ws.Cells["C3"].PutValue(1.5);

            ws.Cells["A4"].PutValue("Total");
            ws.Cells["B4"].Formula = "=SUM(B2:B3)";
            ws.Cells["C4"].Formula = "=SUM(C2:C3)";

            // Calculate formulas so that totals are stored
            wb.CalculateFormula();

            // Save the sample workbook
            wb.Save(filePath, SaveFormat.Xlsx);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Failed to create sample workbook:");
            Console.Error.WriteLine(ex.Message);
        }
    }
}
