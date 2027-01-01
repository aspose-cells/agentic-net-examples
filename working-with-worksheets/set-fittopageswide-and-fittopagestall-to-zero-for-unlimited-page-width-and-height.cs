using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Determine input and output file paths from command‑line arguments.
            // If no input file is supplied, a new workbook will be created.
            string inputPath = args.Length > 0 ? args[0] : null;
            string outputPath = args.Length > 1 ? args[1] : "output_unlimited_pages.xlsx";

            Workbook workbook;

            if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
            {
                // Load an existing workbook.
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                // Create a fresh workbook with a single worksheet.
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook.");
            }

            // Access the first worksheet (index 0).
            Worksheet worksheet = workbook.Worksheets[0];

            // Set unlimited page width and height.
            // In Aspose.Cells, setting FitToPagesWide or FitToPagesTall to 0 disables the
            // corresponding constraint, allowing the content to span any number of pages.
            worksheet.PageSetup.FitToPagesWide = 0;
            worksheet.PageSetup.FitToPagesTall = 0;
            Console.WriteLine("Set FitToPagesWide = 0 and FitToPagesTall = 0 (unlimited).");

            // Optional: define a print area so that the effect can be observed when printing or exporting.
            worksheet.PageSetup.PrintArea = "A1:G50";

            // Save the workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors.
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}