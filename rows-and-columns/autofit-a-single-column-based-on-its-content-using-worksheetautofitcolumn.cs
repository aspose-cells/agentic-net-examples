// Title: How to auto‑fit a single column’s width based on its content with Aspose.Cells Worksheet.AutoFitColumn in C#
// Common Searches: C# Aspose.Cells auto fit column width for a specific column index | using Worksheet.AutoFitColumn to resize column A in .NET | adjust Excel column width automatically with Aspose.Cells example | measure column width before and after AutoFitColumn in Aspose.Cells | save workbook after auto fitting column using Aspose.Cells SaveFormat.Xlsx
// Tags: Worksheet.AutoFitColumn C# | auto fit column width Aspose.Cells | column width measurement Aspose.Cells | save workbook as Xlsx Aspose.Cells | dynamic column sizing Excel .NET

using System;
using Aspose.Cells;

// The sample creates a new workbook, writes three text values into column A, prints the column width before and after calling Worksheet.AutoFitColumn(0), and saves the file as AutoFitColumnDemo.xlsx using the Xlsx format.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate some sample data in column A (index 0)
            worksheet.Cells["A1"].PutValue("Short");
            worksheet.Cells["A2"].PutValue("This is a longer piece of text that should cause the column to expand.");
            worksheet.Cells["A3"].PutValue("Mid-size text");

            // Display column width before auto‑fit
            double widthBefore = worksheet.Cells.GetColumnWidth(0);
            Console.WriteLine($"Column A width before AutoFitColumn: {widthBefore}");

            // Auto‑fit column A (zero‑based index)
            worksheet.AutoFitColumn(0);

            // Display column width after auto‑fit
            double widthAfter = worksheet.Cells.GetColumnWidth(0);
            Console.WriteLine($"Column A width after AutoFitColumn: {widthAfter}");

            // Save the workbook to a file in the current directory
            string outputPath = "AutoFitColumnDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
