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
            Worksheet sheet = workbook.Worksheets[0];

            // Ensure the worksheet has a known name (default is "Sheet1")
            string sheetName = sheet.Name ?? "Sheet1";

            // Define the address of the range on the first worksheet
            string rangeAddress = $"{sheetName}!A1:D10";

            // Add a workbook‑scoped named range called "MyRange"
            // First add the name, then set its RefersTo property.
            NameCollection names = workbook.Worksheets.Names;
            int nameIndex = names.Add("MyRange");
            Name myRange = names[nameIndex];
            myRange.RefersTo = rangeAddress;

            // Optional: Verify that the name was added
            Console.WriteLine($"Named range '{myRange.Text}' refers to: {myRange.RefersTo}");

            // Save the workbook to a file
            string outputPath = "WorkbookScopedNamedRange.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing
            Console.Error.WriteLine($"Error: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}