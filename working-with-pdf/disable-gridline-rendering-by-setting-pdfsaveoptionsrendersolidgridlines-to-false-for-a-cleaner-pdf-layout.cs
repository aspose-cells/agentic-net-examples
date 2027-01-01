using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Paths to the input Excel file and the output PDF file.
        // Ensure that "input.xlsx" exists in the same directory as the executable,
        // or provide an absolute path to an existing workbook.
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        // Verify that the input file is present.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The input file \"{inputPath}\" was not found.");
            return;
        }

        try
        {
            // Load the workbook from the Excel file.
            Workbook workbook = new Workbook(inputPath);

            // Configure PDF save options.
            PdfSaveOptions pdfOptions = new PdfSaveOptions();
            // Note: In the current Aspose.Cells version the option to hide gridlines
            // is not exposed via a property. Gridlines will be rendered according to
            // the default behavior of the library.

            // Ensure the output directory exists.
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook as a PDF using the configured options.
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"PDF successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any exception details to aid troubleshooting.
            Console.WriteLine("An error occurred while converting the workbook to PDF:");
            Console.WriteLine(ex.ToString());
        }
    }
}