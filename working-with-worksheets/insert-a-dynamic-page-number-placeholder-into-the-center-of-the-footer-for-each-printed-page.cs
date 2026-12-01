// Title: Add a dynamic page number placeholder to the center footer of printed pages using Aspose.Cells for .NET
// Common Searches: how to set a centered page number footer in an Excel workbook with Aspose.Cells C# | Aspose.Cells C# place "Page &P of &N" in the center footer for printed sheets | using PageSetup.SetFooter to add dynamic page numbers to Excel footer in .NET | configure Excel print footer with page count placeholder Aspose.Cells C# | example of center footer page numbering with Aspose.Cells for .NET
// Tags: PageSetup.SetFooter center page number Aspose.Cells | dynamic footer placeholder Excel .NET | print footer page numbering Aspose.Cells | center footer page count placeholder C# | Excel workbook page setup footer Aspose.Cells

using System;
using Aspose.Cells;

// The sample creates a new workbook, fills it with sample rows, configures the page setup for portrait A4 with fit‑to‑width, and uses PageSetup.SetFooter to insert the dynamic placeholder "Page &P of &N" into the center footer before saving the file.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Output file name (can be overridden by a command‑line argument)
            string outputPath = args.Length > 0 ? args[0] : "FooterPageNumberDemo.xlsx";

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate the sheet with enough rows to generate multiple printed pages
            for (int row = 0; row < 200; row++)
            {
                worksheet.Cells[row, 0].PutValue($"Row {row + 1}");
                worksheet.Cells[row, 1].PutValue(row * 10);
            }

            // Configure page setup – portrait A4, fit to 1 page wide, unlimited pages tall
            PageSetup pageSetup = worksheet.PageSetup;
            pageSetup.Orientation = PageOrientationType.Portrait;
            pageSetup.PaperSize = PaperSizeType.PaperA4;
            pageSetup.FitToPagesWide = 1;
            pageSetup.FitToPagesTall = 0; // 0 means as many pages tall as needed

            // Insert dynamic page number placeholder into the center footer
            // Footer sections: 0 = left, 1 = center, 2 = right
            pageSetup.SetFooter(1, "Page &P of &N");

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            Console.WriteLine("Center footer now reads: \"Page &P of &N\" (dynamic page numbers).");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while creating the workbook:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
