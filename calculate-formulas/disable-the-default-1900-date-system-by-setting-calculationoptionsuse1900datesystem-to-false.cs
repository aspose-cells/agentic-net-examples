using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new empty workbook
            Workbook workbook = new Workbook();

            // Use the 1904 date system (disables the default 1900 system)
            workbook.Settings.Date1904 = true;

            // Add a sample date to demonstrate the effect
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Cells["A1"].PutValue(new DateTime(2023, 1, 1));

            // Format the cell as a date (built‑in format mm-dd-yy)
            Style dateStyle = workbook.CreateStyle();
            dateStyle.Number = 14;
            sheet.Cells["A1"].SetStyle(dateStyle);

            // Save the workbook
            string outputPath = "output.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}' with 1904 date system enabled.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}