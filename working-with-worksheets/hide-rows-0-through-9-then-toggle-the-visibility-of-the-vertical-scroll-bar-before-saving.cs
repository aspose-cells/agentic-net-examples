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

            // Hide rows 0 through 9 (first ten rows)
            for (int rowIndex = 0; rowIndex <= 9; rowIndex++)
            {
                // Ensure the row exists; accessing via Rows collection will create it if necessary
                Row row = worksheet.Cells.Rows[rowIndex];
                row.IsHidden = true;
            }

            // Toggle the visibility of the vertical scroll bar
            // Get current setting
            bool currentVisibility = workbook.Settings.IsVScrollBarVisible;
            // Set to the opposite value
            workbook.Settings.IsVScrollBarVisible = !currentVisibility;

            // Save the workbook to a file
            string outputPath = "output.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Rows 0-9 hidden and vertical scroll bar visibility toggled (now {(workbook.Settings.IsVScrollBarVisible ? "visible" : "hidden")}).");
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}