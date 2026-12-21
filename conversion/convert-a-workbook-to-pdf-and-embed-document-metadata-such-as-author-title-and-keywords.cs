// Title: Convert Excel (.xlsx) to PDF with embedded author, title, and keywords metadata using Aspose.Cells in C#
// Common Searches: how to set built‑in document properties before saving an Excel workbook as PDF with Aspose.Cells C# | Aspose.Cells export .xlsx to PDF with custom author and title metadata in C# | embed keywords in PDF generated from Excel using Aspose.Cells PdfSaveOptions | C# convert Excel to PDF/A‑1b and include document metadata with Aspose.Cells | use command‑line arguments for input and output paths when converting Excel to PDF with Aspose.Cells
// Tags: Aspose.Cells set built‑in document properties | Excel to PDF conversion with metadata | PdfSaveOptions embed author title keywords | C# workbook to PDF with document properties | Aspose.Cells PDF/A‑1b export with metadata

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Properties;   // Required for BuiltInDocumentPropertyCollection

namespace WorkbookToPdfWithMetadata
{
    // The example loads an .xlsx workbook, assigns built‑in document properties (Author, Title, Keywords) via the BuiltInDocumentPropertyCollection, and saves the workbook as a PDF using PdfSaveOptions. It supports command‑line input/output paths and includes basic error handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths (default values can be overridden via command‑line)
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            if (args.Length >= 1)
                inputPath = args[0];
            if (args.Length >= 2)
                outputPath = args[1];

            // Verify that the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                Environment.Exit(1);
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Set built‑in document properties (metadata)
                BuiltInDocumentPropertyCollection builtInProps = workbook.BuiltInDocumentProperties;
                builtInProps.Author = "John Doe";
                builtInProps.Title = "Sales Report Q4";
                builtInProps.Keywords = "sales,report,2024,q4";

                // Prepare PDF save options (customize as needed)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: create a PDF/A‑1b compliant file
                    // Compliance = PdfCompliance.PdfA1b,
                    // OnePagePerSheet = true
                };

                // Save the workbook as PDF with the embedded metadata
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook \"{inputPath}\" successfully converted to PDF \"{outputPath}\".");
                Console.WriteLine("Embedded metadata:");
                Console.WriteLine($"  Author   : {builtInProps.Author}");
                Console.WriteLine($"  Title    : {builtInProps.Title}");
                Console.WriteLine($"  Keywords : {builtInProps.Keywords}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
