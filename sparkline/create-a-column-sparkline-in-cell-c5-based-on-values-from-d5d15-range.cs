// Title: Create a column sparkline in cell C5 from the D5:D15 range using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add column sparkline to cell C5 using data from D5:D15 | C# generate column sparkline in an Excel workbook with Aspose.Cells and apply a preset style | How to define a sparkline group for range D5:D15 and place it in C5 with Aspose.Cells .NET | Saving an XLSX file after inserting a column sparkline using Aspose.Cells for .NET | Set SparklinePresetStyleType.Style5 for a column sparkline in C# Aspose.Cells
// Tags: column sparkline creation with Aspose.Cells .NET | sparkline group API for Excel in C# | apply preset style to sparkline group Aspose.Cells | populate source range D5:D15 for sparkline | save workbook as XLSX after adding sparkline

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a new workbook, fills cells D5 through D15 with values 1‑11, adds a column sparkline in cell C5 referencing that range, applies a preset style, and saves the result as ColumnSparkline.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate the source data range D5:D15 with sample values
            // Row index is zero‑based, column index is zero‑based (D = 3)
            for (int i = 0; i < 11; i++)
            {
                // D5 corresponds to row 4, column 3
                sheet.Cells[4 + i, 3].PutValue(i + 1);
            }

            // Define the location cell area for the sparkline (C5)
            CellArea location = CellArea.CreateCellArea("C5", "C5");

            // Add a column sparkline group.
            int groupIndex = sheet.SparklineGroups.Add(
                SparklineType.Column,   // correct enum value
                "D5:D15",               // data range
                false,                  // isVertical = false
                location);

            // Customize the sparkline appearance via the group object
            SparklineGroup group = sheet.SparklineGroups[groupIndex];
            group.PresetStyle = SparklinePresetStyleType.Style5; // example preset style

            // Save the workbook
            string outputPath = "ColumnSparkline.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
