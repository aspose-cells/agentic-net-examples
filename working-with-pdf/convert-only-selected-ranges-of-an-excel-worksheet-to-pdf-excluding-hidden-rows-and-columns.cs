using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        // 0 - input Excel file path
        // 1 - output PDF file path
        // 2..n - one or more cell ranges to include (e.g., A1:C10)
        if (args.Length < 3)
        {
            Console.WriteLine("Usage: Program.exe <inputExcelPath> <outputPdfPath> <range1> [<range2> ...]");
            Console.WriteLine("Example: Program.exe input.xlsx output.pdf A1:C10 E5:G12");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file '{inputPath}' does not exist.");
            return;
        }

        // Combine all supplied ranges into a single PrintArea string separated by commas
        string[] rangeArgs = new string[args.Length - 2];
        Array.Copy(args, 2, rangeArgs, 0, rangeArgs.Length);
        string printArea = string.Join(",", rangeArgs);

        try
        {
            // Load the workbook from the specified Excel file
            Workbook workbook = new Workbook(inputPath);

            // Choose the first worksheet (adjust if needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Set the print area to the user‑specified ranges (comma‑separated list)
            worksheet.PageSetup.PrintArea = printArea;

            // Configure PDF save options (one page per sheet)
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true
            };

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the selected ranges as a PDF file
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"PDF successfully created at '{outputPath}'.");
            Console.WriteLine($"Included ranges: {printArea}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during conversion:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}