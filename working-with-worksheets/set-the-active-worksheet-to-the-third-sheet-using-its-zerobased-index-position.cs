using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (initially contains one worksheet)
            Workbook workbook = new Workbook();

            // Add two more worksheets so we have at least three sheets
            workbook.Worksheets.Add("SecondSheet");
            workbook.Worksheets.Add("ThirdSheet");

            // Populate each sheet with a simple identifier (optional)
            workbook.Worksheets[0].Cells["A1"].PutValue("First sheet");
            workbook.Worksheets[1].Cells["A1"].PutValue("Second sheet");
            workbook.Worksheets[2].Cells["A1"].PutValue("Third sheet");

            // Set the active worksheet to the third sheet (zero‑based index = 2)
            workbook.Worksheets.ActiveSheetIndex = 2;

            // Verify the active sheet index and name
            Console.WriteLine($"Active sheet index: {workbook.Worksheets.ActiveSheetIndex}");
            Console.WriteLine($"Active sheet name: {workbook.Worksheets[workbook.Worksheets.ActiveSheetIndex].Name}");

            // Save the workbook to the desktop
            string outputPath = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                "ActiveSheetDemo.xlsx");

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}