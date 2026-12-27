using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Paths for input and output files
        string inputPath = "input.xlsx";
        string outputPath = "output_fit_to_pages_tall.xlsx";

        try
        {
            Workbook workbook;

            // If an input file exists, load it; otherwise create a new workbook with sample data
            if (File.Exists(inputPath))
            {
                Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                workbook = new Workbook(inputPath);
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                Cells cells = ws.Cells;

                // Populate some rows to demonstrate the fit-to-pages-tall setting
                for (int row = 0; row < 200; row++)
                {
                    cells[row, 0].PutValue($"Row {row + 1}");
                    cells[row, 1].PutValue($"Sample data for column B, row {row + 1}");
                }

                // Optionally set a print area covering the populated range
                ws.PageSetup.PrintArea = "A1:B200";
            }

            // Access the first worksheet (or any specific worksheet you need)
            Worksheet worksheet = workbook.Worksheets[0];

            // Configure the page setup to fit all rows on a single printed page (tall)
            // FitToPagesTall = 1 means "fit all rows to 1 page tall"
            // Setting FitToPagesWide to 0 leaves the width automatic (you can change it if needed)
            worksheet.PageSetup.FitToPagesTall = 1;
            worksheet.PageSetup.FitToPagesWide = 0; // 0 = automatic width

            // Optional: ensure the orientation and paper size are reasonable for the demo
            worksheet.PageSetup.Orientation = PageOrientationType.Portrait;
            worksheet.PageSetup.PaperSize = PaperSizeType.PaperA4;

            // Save the modified workbook
            Console.WriteLine($"Saving workbook with FitToPagesTall=1 to \"{outputPath}\"...");
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine("Operation completed successfully.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}