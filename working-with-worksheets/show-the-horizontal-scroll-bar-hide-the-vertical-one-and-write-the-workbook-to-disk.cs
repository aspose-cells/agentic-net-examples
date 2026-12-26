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

            // Access the workbook settings
            WorkbookSettings settings = workbook.Settings;

            // Show the horizontal scroll bar
            settings.IsHScrollBarVisible = true;

            // Hide the vertical scroll bar
            settings.IsVScrollBarVisible = false;

            // Add a simple message to demonstrate the workbook content
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Cells["A1"].PutValue("Horizontal scroll bar is visible; vertical scroll bar is hidden.");

            // Define the output file path
            string outputPath = "ScrollBarDemo.xlsx";

            // Save the workbook to disk in XLSX format
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}