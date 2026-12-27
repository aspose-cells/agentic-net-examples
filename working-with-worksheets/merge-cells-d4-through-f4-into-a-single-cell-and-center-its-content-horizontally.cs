using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace MergeCellsExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Access the cells collection
                Cells cells = worksheet.Cells;

                // Define and merge the range D4:F4
                AsposeRange mergeRange = cells.CreateRange("D4", "F4");
                mergeRange.Merge();

                // Put a value into the merged cell (upper‑left cell of the range)
                cells["D4"].PutValue("Merged and Centered");

                // Retrieve the style of the merged cell
                Style style = cells["D4"].GetStyle();

                // Center the text horizontally and vertically
                style.HorizontalAlignment = TextAlignmentType.Center;
                style.VerticalAlignment = TextAlignmentType.Center;

                // Apply the modified style back to the merged cell
                cells["D4"].SetStyle(style);

                // Save the workbook
                string outputPath = "MergedCells.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully merged cells D4:F4 and saved the workbook to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while merging cells:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}