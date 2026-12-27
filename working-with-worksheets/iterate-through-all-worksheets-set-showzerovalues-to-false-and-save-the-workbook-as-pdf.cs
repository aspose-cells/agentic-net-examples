using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.pdf";

        try
        {
            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a sample workbook
            if (File.Exists(inputPath))
            {
                Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                workbook = new Workbook(inputPath);
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                workbook = CreateSampleWorkbook();
            }

            // Hide zero values in all worksheets by applying a custom number format that suppresses zeros
            HideZeroValues(workbook);
            Console.WriteLine("Zero values have been hidden in all worksheets.");

            // Prepare PDF save options (default options are sufficient for this task)
            PdfSaveOptions pdfOptions = new PdfSaveOptions();

            // Save the workbook as PDF
            Console.WriteLine($"Saving workbook as PDF to \"{outputPath}\"...");
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine("PDF file created successfully.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }

    /// <summary>
    /// Iterates through all worksheets and applies a custom number format that hides zero values.
    /// </summary>
    private static void HideZeroValues(Workbook workbook)
    {
        // Create a style with a custom number format that does not display zeros
        Style zeroHideStyle = workbook.CreateStyle();
        zeroHideStyle.Custom = ";;;" ; // Excel custom format: hide positive, negative, and zero values

        // Apply the style to every cell that contains a numeric zero
        foreach (Worksheet ws in workbook.Worksheets)
        {
            Cells cells = ws.Cells;
            foreach (Cell cell in cells)
            {
                if (cell.Value != null && cell.Value is double d && d == 0.0)
                {
                    cell.SetStyle(zeroHideStyle);
                }
                else if (cell.Value != null && cell.Value is int i && i == 0)
                {
                    cell.SetStyle(zeroHideStyle);
                }
            }
        }
    }

    // Helper method to create a simple workbook with some data
    private static Workbook CreateSampleWorkbook()
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        ws.Name = "SampleData";

        // Populate sample data, including zero values
        ws.Cells["A1"].PutValue("Item");
        ws.Cells["B1"].PutValue("Quantity");
        ws.Cells["A2"].PutValue("Apples");
        ws.Cells["B2"].PutValue(10);
        ws.Cells["A3"].PutValue("Bananas");
        ws.Cells["B3"].PutValue(0);   // Zero value that should be hidden
        ws.Cells["A4"].PutValue("Cherries");
        ws.Cells["B4"].PutValue(5);

        // Add a second worksheet to demonstrate iteration
        Worksheet ws2 = wb.Worksheets.Add("SecondSheet");
        ws2.Cells["A1"].PutValue("Value");
        ws2.Cells["A2"].PutValue(0); // Another zero value

        return wb;
    }
}