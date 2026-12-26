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

            // Add some sample data (optional, just to illustrate the sheet)
            worksheet.Cells["A1"].PutValue("Item");
            worksheet.Cells["B1"].PutValue("Quantity");
            worksheet.Cells["A2"].PutValue("Apple");
            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["A3"].PutValue("Orange");
            worksheet.Cells["B3"].PutValue(15);

            // Set the worksheet zoom to 75%
            worksheet.Zoom = 75; // Zoom is an integer percentage between 10 and 400

            Console.WriteLine($"Worksheet \"{worksheet.Name}\" zoom set to {worksheet.Zoom}%.");

            // Save the workbook to a file
            string outputPath = "ZoomDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any errors that occur
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}