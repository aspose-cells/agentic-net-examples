using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // ------------------------------------------------------------
        // Apply Aspose.Cells license to suppress evaluation watermarks
        // ------------------------------------------------------------
        try
        {
            // The License class is in the Aspose.Cells namespace.
            // It looks for the license file in the specified location.
            var license = new License();

            // Assume the license file (Aspose.Cells.lic) is placed in the
            // same folder as the executable. Adjust the path as needed.
            string licensePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Aspose.Cells.lic");

            if (File.Exists(licensePath))
            {
                license.SetLicense(licensePath);
                Console.WriteLine("Aspose.Cells license applied successfully.");
            }
            else
            {
                Console.WriteLine($"License file not found at '{licensePath}'. Running in evaluation mode.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("Failed to set Aspose.Cells license: " + ex.Message);
        }

        // ------------------------------------------------------------
        // Create a workbook and perform some basic operations
        // ------------------------------------------------------------
        try
        {
            // Create a new workbook (in licensed mode if the license was set)
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Get the Cells collection
            Cells cells = sheet.Cells;

            // Populate some sample data
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Price");
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(2.5);
            cells["A3"].PutValue("Orange");
            cells["B3"].PutValue(1.8);
            cells["A4"].PutValue("Total:");
            cells["B4"].Formula = "=SUM(B2:B3)";

            // Calculate formulas
            workbook.CalculateFormula();

            // Save the workbook – no evaluation watermark should appear
            string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "LicensedWorkbook.xlsx");
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error while creating or saving the workbook: " + ex.Message);
        }
    }
}