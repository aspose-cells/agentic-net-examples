using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access workbook settings
            WorkbookSettings settings = workbook.Settings;

            // Show the vertical scroll bar
            settings.IsVScrollBarVisible = true;

            // Hide the horizontal scroll bar
            settings.IsHScrollBarVisible = false;

            // Add a sample worksheet and some data (optional, just for demonstration)
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DemoSheet";
            sheet.Cells["A1"].PutValue("Vertical scroll bar is visible; horizontal scroll bar is hidden.");

            // Define output file path
            string outputFile = "VerticalScrollVisible.xlsx";

            // Save the workbook to disk in XLSX format
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}