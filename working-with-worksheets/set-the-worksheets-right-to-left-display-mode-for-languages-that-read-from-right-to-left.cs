using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (default has one worksheet)
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Enable right‑to‑left display mode for the worksheet
            worksheet.DisplayRightToLeft = true;

            // Add some sample data to visualize the effect
            worksheet.Cells["A1"].PutValue("Leftmost cell (A1)");
            worksheet.Cells["Z1"].PutValue("Rightmost cell (Z1)");

            // Save the workbook to a file
            string outputPath = "RightToLeftDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\" with DisplayRightToLeft = {worksheet.DisplayRightToLeft}");

            // Reload the workbook to confirm the property persisted
            Workbook reloaded = new Workbook(outputPath);
            bool rtl = reloaded.Worksheets[0].DisplayRightToLeft;
            Console.WriteLine($"Reloaded worksheet DisplayRightToLeft = {rtl}");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}