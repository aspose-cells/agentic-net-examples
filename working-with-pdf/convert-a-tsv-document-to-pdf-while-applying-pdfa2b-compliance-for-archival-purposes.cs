using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsTsvToPdfA2b
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input TSV and output PDF file paths
            string inputTsvPath = "input.tsv";
            string outputPdfPath = "output.pdf";

            try
            {
                // Ensure the input TSV file exists; if not, create a simple sample file
                if (!File.Exists(inputTsvPath))
                {
                    Console.WriteLine($"Input file \"{inputTsvPath}\" not found. Creating a sample TSV file.");
                    string[] sampleLines =
                    {
                        "Name\tQuantity\tPrice",
                        "Apple\t10\t0.5",
                        "Banana\t5\t0.3",
                        "Orange\t8\t0.4"
                    };
                    File.WriteAllLines(inputTsvPath, sampleLines);
                }

                // Load the TSV file into a Workbook using LoadOptions
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Tsv);
                Workbook workbook = new Workbook(inputTsvPath, loadOptions);

                // Optional: calculate any formulas that may be present
                workbook.CalculateFormula();

                // Configure PDF save options for PDF/A‑2b compliance
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
                {
                    // Set PDF/A‑2b compliance
                    Compliance = PdfCompliance.PdfA2b,

                    // Optional: one page per worksheet for better readability
                    OnePagePerSheet = true,

                    // Optional: embed standard Windows fonts (required for PDF/A)
                    EmbedStandardWindowsFonts = true
                };

                // Save the workbook as a PDF file with the specified options
                workbook.Save(outputPdfPath, pdfSaveOptions);

                Console.WriteLine($"Conversion successful. PDF saved to \"{outputPdfPath}\" with PDF/A‑2b compliance.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}