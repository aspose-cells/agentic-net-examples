using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (default format is XLSX)
            Workbook workbook = new Workbook();

            // Access the first worksheet in the workbook
            Worksheet worksheet = workbook.Worksheets[0];

            // Set the worksheet tab color to teal
            worksheet.TabColor = Color.Teal;

            // Optionally give the worksheet a meaningful name
            worksheet.Name = "TealSheet";

            // Define the output file path
            string outputPath = "TealTabColor.xlsx";

            // Save the workbook with the tab color applied
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}' with the tab color set to teal.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}