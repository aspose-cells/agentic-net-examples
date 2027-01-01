using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Define input and output file names
        string inputFile = "input.xlsx";
        string outputFile = "output.xps";

        try
        {
            // Ensure the input file exists; create a sample workbook if it does not
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Input file \"{inputFile}\" not found. Creating a sample workbook.");
                CreateSampleWorkbook(inputFile);
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputFile);
            Console.WriteLine($"Workbook \"{inputFile}\" loaded successfully. Contains {workbook.Worksheets.Count} worksheet(s).");

            // Apply page setup to each worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Set orientation to Landscape
                sheet.PageSetup.Orientation = PageOrientationType.Landscape;

                // Fit to one page wide (height will be adjusted automatically)
                sheet.PageSetup.FitToPagesWide = 1;
                sheet.PageSetup.FitToPagesTall = 0; // 0 means "auto"
            }

            // Prepare XPS save options
            XpsSaveOptions saveOptions = new XpsSaveOptions
            {
                // Render each sheet on a single page (works well with FitToPagesWide)
                OnePagePerSheet = true
            };

            // Save the workbook as XPS
            workbook.Save(outputFile, saveOptions);
            Console.WriteLine($"Workbook saved as XPS to \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }

    // Helper method to create a simple workbook with some data
    private static void CreateSampleWorkbook(string path)
    {
        try
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "SampleData";

            // Populate a few rows and columns with sample data
            ws.Cells["A1"].PutValue("Item");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");

            for (int i = 2; i <= 10; i++)
            {
                ws.Cells[$"A{i}"].PutValue($"Product {i - 1}");
                ws.Cells[$"B{i}"].PutValue(i * 5);
                ws.Cells[$"C{i}"].PutValue(i * 1.99);
            }

            wb.Save(path, SaveFormat.Xlsx);
            Console.WriteLine($"Sample workbook created at \"{path}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Failed to create sample workbook:");
            Console.Error.WriteLine(ex.Message);
        }
    }
}