// Title: Set font size, color, and underline for an entire Excel column using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to change font size and color for a whole column | apply underline to an Excel column with Aspose.Cells .NET API | set column B font to blue and 14pt using Aspose.Cells in C# | use GetStyle and SetStyle to format an entire column in Aspose.Cells
// Tags: column font styling Aspose.Cells | set column font size C# | apply blue font color to Excel column Aspose.Cells | underline column text Aspose.Cells .NET | GetStyle SetStyle column formatting Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsColumnFontDemo
{
    // The example creates a workbook, accesses column B, retrieves its style with GetStyle, sets the font size to 14 points, color to blue, and applies a single underline, then reassigns the style using SetStyle and saves the file as StyledColumn.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output file name
            string outputPath = "StyledColumn.xlsx";

            try
            {
                // Create a new workbook (default format is Xlsx)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some sample data in column B (index 1)
                worksheet.Cells["B1"].PutValue("Header");
                for (int row = 1; row <= 9; row++)
                {
                    worksheet.Cells[row, 1].PutValue($"Item {row}");
                }

                // Retrieve the column object for column B (zero‑based index)
                Column column = worksheet.Cells.Columns[1];

                // Get the current style of the column using the recommended API
                Style columnStyle = column.GetStyle();

                // Configure font settings
                columnStyle.Font.Size = 14;                                   // Font size 14 points
                columnStyle.Font.Color = Color.Blue;                         // Font color blue
                columnStyle.Font.Underline = FontUnderlineType.Single;       // Single underline

                // Apply the modified style back to the column
                column.SetStyle(columnStyle);

                // Save the workbook to the specified file
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
