using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program <input.xlsx> <output.pdf>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the XLSX workbook from the specified file path
            Workbook workbook = new Workbook(inputPath);

            // Optionally, you can configure PDF save options here
            // PdfSaveOptions pdfOptions = new PdfSaveOptions
            // {
            //     OnePagePerSheet = true,
            //     Compliance = PdfCompliance.PdfA1b
            // };
            // workbook.Save(outputPath, pdfOptions);

            // Save the workbook as a PDF document
            workbook.Save(outputPath, SaveFormat.Pdf);

            Console.WriteLine($"Successfully converted \"{Path.GetFileName(inputPath)}\" to PDF.");
            Console.WriteLine($"PDF saved at: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during conversion:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}