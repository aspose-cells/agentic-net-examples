using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Create a new workbook (you can also load an existing file by using new Workbook("input.xlsx"))
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Add some sample data so the printed page is not empty
            worksheet.Cells["A1"].PutValue("Sample Header");
            worksheet.Cells["A2"].PutValue("Sample Data 1");
            worksheet.Cells["A3"].PutValue("Sample Data 2");
            worksheet.Cells["A4"].PutValue("Sample Data 3");

            // Retrieve the PageSetup object for the worksheet
            PageSetup pageSetup = worksheet.PageSetup;

            // Set narrow print margins (values are in inches)
            // Default margins are usually around 0.75 inches; here we use 0.25 inches
            pageSetup.LeftMargin   = 0.25;
            pageSetup.RightMargin  = 0.25;
            pageSetup.TopMargin    = 0.25;
            pageSetup.BottomMargin = 0.25;

            // Optionally, also reduce header and footer margins
            pageSetup.HeaderMargin = 0.20;
            pageSetup.FooterMargin = 0.20;

            // Save the workbook to a file
            string outputPath = "NarrowMargins.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}' with narrow print margins.");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing
            Console.Error.WriteLine("An error occurred: " + ex.Message);
        }
    }
}