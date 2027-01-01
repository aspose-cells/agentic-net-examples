using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputFile = "input.xlsx";
        string outputFile = "output.pdf";

        try
        {
            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a new one with sample data
            if (File.Exists(inputFile))
            {
                Console.WriteLine($"Loading workbook from \"{inputFile}\"...");
                workbook = new Workbook(inputFile);
            }
            else
            {
                Console.WriteLine($"Input file \"{inputFile}\" not found. Creating a sample workbook.");
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleData";

                // Populate some sample data
                ws.Cells["A1"].PutValue("Product");
                ws.Cells["B1"].PutValue("Quantity");
                ws.Cells["C1"].PutValue("Price");
                ws.Cells["A2"].PutValue("Apple");
                ws.Cells["B2"].PutValue(10);
                ws.Cells["C2"].PutValue(0.5);
                ws.Cells["A3"].PutValue("Banana");
                ws.Cells["B3"].PutValue(20);
                ws.Cells["C3"].PutValue(0.3);
                ws.Cells["A4"].PutValue("Total");
                ws.Cells["C4"].Formula = "=SUM(C2:C3)";

                // Save the sample workbook for future runs
                workbook.Save(inputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook saved as \"{inputFile}\".");
            }

            // Access the first worksheet (or any specific worksheet you need)
            Worksheet worksheet = workbook.Worksheets[0];

            // Set page orientation to Landscape
            worksheet.PageSetup.Orientation = PageOrientationType.Landscape;
            Console.WriteLine("Page orientation set to Landscape.");

            // Enable FitToPagesWide = 1 (fit all columns on one page)
            worksheet.PageSetup.FitToPagesWide = 1;
            // Optionally, let the height adjust automatically
            worksheet.PageSetup.FitToPagesTall = 0;
            Console.WriteLine("FitToPagesWide set to 1 (fit all columns on one page).");

            // Prepare PDF save options (optional: you can customize further if needed)
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Example: set compliance to PDF/A-1b if required
                // Compliance = PdfCompliance.PdfA1b,
                OnePagePerSheet = false // keep original pagination
            };

            // Save the workbook as a PDF
            workbook.Save(outputFile, pdfOptions);
            Console.WriteLine($"Workbook successfully saved as PDF to \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred during processing:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}