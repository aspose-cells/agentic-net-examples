using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (default format is XLSX)
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate some sample data (optional, just to have content)
            worksheet.Cells["A1"].PutValue("Sample Data");
            for (int row = 1; row <= 20; row++)
            {
                worksheet.Cells[row, 0].PutValue($"Row {row}");
                worksheet.Cells[row, 1].PutValue(row * 10);
            }

            // Retrieve the PageSetup object for the worksheet
            PageSetup pageSetup = worksheet.PageSetup;

            // Insert a dynamic page number placeholder into the center footer.
            // &P = current page number, &N = total number of pages.
            pageSetup.SetFooter(1, "Page &P of &N");

            // (Optional) Set additional page setup properties
            pageSetup.Orientation = PageOrientationType.Portrait;
            pageSetup.PaperSize = PaperSizeType.PaperA4;

            // Save the workbook to a file
            string outputFile = "FooterPageNumberDemo.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
            Console.WriteLine("The center footer now displays a dynamic page number on each printed page.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}