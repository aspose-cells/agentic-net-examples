using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Put sample text into cell B2
            worksheet.Cells["B2"].PutValue("Merged and Centered");

            // Create a range that spans B2:D2 and merge it
            Aspose.Cells.Range mergeRange = worksheet.Cells.CreateRange("B2", "D2");
            mergeRange.Merge();

            // Retrieve the style of the top‑left cell (B2) and set horizontal alignment to center
            Style mergedStyle = worksheet.Cells["B2"].GetStyle();
            mergedStyle.HorizontalAlignment = TextAlignmentType.Center;
            worksheet.Cells["B2"].SetStyle(mergedStyle);

            // Save the workbook
            string outputPath = "MergedCellsExample.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}