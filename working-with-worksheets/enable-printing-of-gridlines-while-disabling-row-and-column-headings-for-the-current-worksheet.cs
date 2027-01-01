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

            // Access the first (default) worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Enable printing of gridlines
            worksheet.PageSetup.PrintGridlines = true;

            // Disable printing of row and column headings
            worksheet.PageSetup.PrintHeadings = false;

            // Optional: add some sample data so the effect can be seen when printed or previewed
            worksheet.Cells["A1"].PutValue("Sample");
            worksheet.Cells["B2"].PutValue(123);
            worksheet.Cells["C3"].PutValue(DateTime.Now);

            // Save the workbook to a file
            string outputPath = "PrintGridlines_NoHeadings.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            Console.WriteLine("Gridlines will be printed, while row/column headings will be omitted.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}