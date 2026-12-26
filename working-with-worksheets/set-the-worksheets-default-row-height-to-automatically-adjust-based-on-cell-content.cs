using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate some cells with varying content to demonstrate auto‑row height
            worksheet.Cells["A1"].PutValue("Short text");
            worksheet.Cells["A2"].PutValue("This is a longer piece of text that should cause the row height to increase automatically.");
            worksheet.Cells["A3"].PutValue("Line1\nLine2\nLine3"); // Multi‑line text
            worksheet.Cells["A4"].PutValue("Another short text");

            // Apply auto‑fit to all rows in the worksheet.
            // This adjusts each row's height based on the content of its cells.
            worksheet.AutoFitRows();

            // Optionally, you can auto‑fit a specific range of rows:
            // worksheet.AutoFitRows(0, 3); // rows 0‑3 (A1‑A4)

            // Save the workbook to a file
            string outputPath = "AutoFitRowsDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}