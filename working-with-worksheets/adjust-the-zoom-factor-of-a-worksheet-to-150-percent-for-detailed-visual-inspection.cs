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

            // Set the zoom factor to 150%
            // Valid range is 10 to 400
            worksheet.Zoom = 150;

            // Output the current zoom to confirm
            Console.WriteLine($"Worksheet \"{worksheet.Name}\" zoom set to {worksheet.Zoom}%.");

            // Save the workbook to verify the setting persists
            string outputPath = "ZoomDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}