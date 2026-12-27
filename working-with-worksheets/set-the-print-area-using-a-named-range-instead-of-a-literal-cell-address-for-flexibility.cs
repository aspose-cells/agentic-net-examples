using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "DataSheet";

            // Populate some sample data
            worksheet.Cells["A1"].PutValue("Item");
            worksheet.Cells["B1"].PutValue("Quantity");
            for (int row = 2; row <= 10; row++)
            {
                worksheet.Cells[$"A{row}"].PutValue($"Product {row - 1}");
                worksheet.Cells[$"B{row}"].PutValue(row * 5);
            }

            // Define a named range that will serve as the print area
            string rangeAddress = "A1:B10";
            string namedRange = "MyPrintArea";

            // Add the named range to the workbook's name collection
            NameCollection names = workbook.Worksheets.Names;
            int nameIndex = names.Add(namedRange);               // create the name
            Name name = names[nameIndex];
            name.RefersTo = rangeAddress;                        // set the address it refers to

            // Verify that the named range was created correctly
            Console.WriteLine($"Named range '{namedRange}' refers to: {name.RefersTo}");

            // Set the print area using the named range
            worksheet.PageSetup.PrintArea = namedRange;

            // Optional: adjust other page setup settings
            worksheet.PageSetup.Orientation = PageOrientationType.Portrait;
            worksheet.PageSetup.FitToPagesWide = 1;
            worksheet.PageSetup.FitToPagesTall = 0;

            // Save the workbook
            string outputPath = "PrintAreaWithNamedRange.xlsx";

            // Ensure the directory exists before saving
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors without hiding them
            Console.Error.WriteLine($"Error: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}