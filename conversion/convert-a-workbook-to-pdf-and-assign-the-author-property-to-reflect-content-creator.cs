// Title: Convert an Excel workbook to PDF and set the Author metadata using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells convert .xlsx to PDF and set document author property | How to assign author metadata when saving Excel as PDF with Aspose.Cells | Aspose.Cells PdfSaveOptions set BuiltInDocumentProperties.Author in C# | Save Excel workbook as PDF with custom author name using Aspose.Cells .NET | Embedding author information in PDF generated from Excel with Aspose.Cells
// Tags: Aspose.Cells PDF conversion with author metadata | C# BuiltInDocumentProperties.Author setting | PdfSaveOptions configuration for Excel to PDF | Aspose.Cells workbook.Save to PDF with custom properties | embed standard Windows fonts Aspose.Cells PDF

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfWithAuthor
{
    // The example loads an existing .xlsx file (or creates a simple workbook), sets the BuiltInDocumentProperties.Author to a specified creator name, configures PdfSaveOptions (including embedding standard Windows fonts), and saves the workbook as a PDF using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command line arguments
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            try
            {
                // Load the workbook (if the file does not exist we create a simple one)
                Workbook workbook;
                if (System.IO.File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Sample";
                    ws.Cells["A1"].PutValue("Hello Aspose.Cells!");
                    ws.Cells["A2"].PutValue(DateTime.Now);
                }

                // ------------------------------------------------------------
                // Set the author property (metadata) of the workbook.
                // This property is stored in the built‑in document properties.
                // ------------------------------------------------------------
                string authorName = "John Doe";
                workbook.BuiltInDocumentProperties.Author = authorName;
                Console.WriteLine($"Author property set to \"{authorName}\".");

                // ------------------------------------------------------------
                // Prepare PDF save options.
                // PdfSaveOptions resides in Aspose.Cells.Rendering namespace.
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: embed standard Windows fonts (default true)
                    EmbedStandardWindowsFonts = true,

                    // Example: set compliance to PDF/A‑1b (optional)
                    // Compliance = PdfCompliance.PdfA1b,

                    // Example: set the document title to match the workbook title
                    // (if you want the PDF title to be visible in viewers)
                    // DocumentTitle = workbook.BuiltInDocumentProperties.Title
                };

                // Save the workbook as PDF using the options defined above.
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully converted to PDF: \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                // Output full exception details – never hide failures.
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.ToString());
                Environment.Exit(1);
            }
        }
    }
}
