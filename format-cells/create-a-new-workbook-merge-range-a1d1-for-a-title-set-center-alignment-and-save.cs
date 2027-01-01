// Title: Generate an XLSX workbook, merge cells A1 to D1 for a centered bold title, and save with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# merge A1:D1 and center title text | How to create a merged title row with bold and centered alignment using Aspose.Cells .NET | Saving a workbook with a merged header range in XLSX via Aspose.Cells C# | Apply horizontal and vertical center alignment to merged cells in Aspose.Cells | Create a new workbook and merge cells for a title using Aspose.Cells API
// Tags: Aspose.Cells range merging technique | centered title style in XLSX workbook | initialize workbook and save as Xlsx using Aspose | apply bold formatting to merged cell | create merged header row Aspose.Cells

using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace AsposeCellsMergeTitle
{
    // The example creates a new XLSX workbook, merges the range A1:D1 on the first worksheet, inserts "My Title" into the merged cell, applies a style that centers the text both horizontally and vertically and makes it bold, then saves the file as MergedTitle.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Create a range that spans A1:D1
                AsposeRange titleRange = worksheet.Cells.CreateRange("A1", "D1");

                // Merge the cells in the range
                titleRange.Merge();

                // Put a title text into the merged cell (upper‑left cell of the range)
                Cell titleCell = worksheet.Cells["A1"];
                titleCell.PutValue("My Title");

                // Create a style with centered alignment
                Style style = workbook.CreateStyle();
                style.HorizontalAlignment = TextAlignmentType.Center;
                style.VerticalAlignment = TextAlignmentType.Center;
                style.Font.IsBold = true; // optional: make the title bold

                // Apply the style to the merged cell
                titleCell.SetStyle(style);

                // Save the workbook to a file
                string outputPath = "MergedTitle.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
