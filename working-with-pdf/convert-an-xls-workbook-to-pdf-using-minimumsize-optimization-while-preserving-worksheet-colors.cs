using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace XlsToPdfConverter
{
    class Program
    {
        /// <summary>
        /// Converts an XLS workbook to PDF using MinimumSize optimization while preserving worksheet colors.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the source XLS file (required).
        /// args[1] - Path to the destination PDF file (required).
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length < 2)
            {
                Console.WriteLine("Usage: XlsToPdfConverter <source.xls> <output.pdf>");
                return;
            }

            string sourcePath = args[0];
            string outputPath = args[1];

            try
            {
                // Load the XLS workbook
                Workbook workbook = new Workbook(sourcePath);

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Optimize for minimum file size (print quality may be reduced)
                    OptimizationType = PdfOptimizationType.MinimumSize,

                    // Preserve worksheet colors (default behavior, but explicitly set to true for clarity)
                    // The property is not directly exposed; colors are retained automatically.
                    // If you need to ensure that the palette is not reduced, you can set
                    // the following option (available in newer versions):
                    // pdfOptions.Compliance = PdfCompliance.PdfA1b; // example, not required for colors
                };

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully converted '{sourcePath}' to PDF with MinimumSize optimization.");
                Console.WriteLine($"Output file: {outputPath}");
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