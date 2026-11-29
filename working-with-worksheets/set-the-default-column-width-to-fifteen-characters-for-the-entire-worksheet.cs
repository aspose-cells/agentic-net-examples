// Title: How to set the default column width to 15 characters for an entire worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set worksheet default column width to 15 characters | Set global column width for all columns in an Excel workbook with Aspose.Cells | C# Aspose.Cells StandardWidth property example | Change default column width for new Excel sheet using Aspose.Cells .NET | Apply a uniform column width across a worksheet in Aspose.Cells
// Tags: worksheet default column width Aspose.Cells | Cells.StandardWidth property C# | set column width for entire sheet .NET | Aspose.Cells global column width configuration | Excel column width characters Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new Workbook, accesses its first Worksheet, and sets the worksheet's default column width to 15 characters via the Cells.StandardWidth property. Sample data is added to demonstrate the effect, and the workbook is saved as an XLSX file.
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

            // Set the default column width for the entire worksheet to 15 characters
            // The StandardWidth property is expressed in character units.
            worksheet.Cells.StandardWidth = 15;

            // (Optional) Add some sample data to demonstrate the width effect
            worksheet.Cells["A1"].PutValue("Short");
            worksheet.Cells["B1"].PutValue("This is a longer text that will wrap according to the column width.");

            // Save the workbook to a file
            string outputPath = "DefaultColumnWidth.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'. Default column width set to 15 characters.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
