// Title: How to merge the first worksheet row into a single header that spans all columns using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells merge first row into one header cell across dynamic columns | Create a merged header row from A1 to the last column with Aspose.Cells .NET | Apply centered bold style to a merged header range in Aspose.Cells C# example | Programmatically determine column count and merge range for a header using Aspose.Cells | Save workbook after merging the first row header with Aspose.Cells for .NET
// Tags: merge first row range Aspose.Cells | dynamic column count header merge C# | centered bold style merged cells Aspose.Cells | save workbook with merged header Xlsx Aspose.Cells | create range A1 to last column Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a new workbook, writes sample column titles to the first row, calculates the number of columns, builds a range from A1 to the last column, merges that range into a single header cell, inserts header text, applies centered bold formatting, and saves the file as MergedHeader.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook.
            Workbook workbook = new Workbook();

            // Access the first worksheet.
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // Determine how many columns the header should span.
            // For this example we will create 5 columns (A‑E) with sample data.
            // In a real scenario you might calculate this from existing data.
            // ------------------------------------------------------------
            int totalColumns = 5;
            for (int col = 0; col < totalColumns; col++)
            {
                sheet.Cells[0, col].PutValue($"Column {col + 1}");
            }

            // Build the address of the range that covers the entire first row.
            string startCell = "A1";
            string endCell = CellsHelper.CellIndexToName(0, totalColumns - 1); // e.g., "E1"

            // Create the range and merge it to form a single header cell.
            Aspose.Cells.Range headerRange = sheet.Cells.CreateRange(startCell, endCell);
            headerRange.Merge();

            // Put the header text into the merged cell.
            sheet.Cells[startCell].PutValue("Combined Header");

            // Apply a simple style: centered, bold, larger font.
            Style headerStyle = workbook.CreateStyle();
            headerStyle.HorizontalAlignment = TextAlignmentType.Center;
            headerStyle.VerticalAlignment = TextAlignmentType.Center;
            headerStyle.Font.IsBold = true;
            headerStyle.Font.Size = 14;

            // Apply the style to the merged range.
            StyleFlag flag = new StyleFlag { All = true };
            headerRange.ApplyStyle(headerStyle, flag);

            // Save the workbook.
            string outputPath = "MergedHeader.xlsx";

            // Ensure the directory exists before saving.
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
