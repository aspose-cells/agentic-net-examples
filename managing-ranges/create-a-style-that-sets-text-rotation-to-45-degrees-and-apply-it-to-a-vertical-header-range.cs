// Title: How to create a 45‑degree text rotation style and apply it to a vertical header range (A1:A10) using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set cell text rotation to 45 degrees for a column range | Apply custom style with rotated text to header cells using Aspose.Cells .NET | Use StyleFlag to apply rotation, alignment, and font to a range in Aspose.Cells | Create vertical header with rotated text in Excel using Aspose.Cells for .NET | Aspose.Cells example for rotating header text in a single column
// Tags: Aspose.Cells rotated text style C# | apply StyleFlag rotation Aspose.Cells | vertical header range formatting Aspose.Cells | text rotation angle 45 Aspose.Cells | custom cell style for column A Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsStyleRotationDemo
{
    // The example creates a new Workbook, defines a Style with a 45‑degree RotationAngle, centered alignment, text wrapping, and a blue Arial font, configures a StyleFlag to include those attributes, builds a range covering cells A1:A10, applies the rotated style to that range, and saves the workbook as VerticalHeaderRotatedStyle.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some sample data (optional, just for visual verification)
                for (int row = 0; row < 10; row++)
                {
                    worksheet.Cells[row, 0].PutValue($"Header {row + 1}");
                    worksheet.Cells[row, 1].PutValue(row * 10);
                }

                // Define the style with a 45‑degree text rotation
                Style rotatedStyle = workbook.CreateStyle();
                rotatedStyle.RotationAngle = 45;               // Text rotation
                rotatedStyle.HorizontalAlignment = TextAlignmentType.Center;
                rotatedStyle.VerticalAlignment = TextAlignmentType.Center;
                rotatedStyle.IsTextWrapped = true;
                rotatedStyle.Font.Name = "Arial";
                rotatedStyle.Font.Size = 12;
                rotatedStyle.Font.Color = Color.Blue;

                // Define which formatting aspects should be applied
                StyleFlag flag = new StyleFlag
                {
                    Rotation = true,
                    HorizontalAlignment = true,
                    VerticalAlignment = true,
                    WrapText = true,
                    Font = true
                };

                // Define the vertical header range (first column A1:A10)
                int startRow = 0;      // zero‑based index
                int startColumn = 0;   // column A
                int rowCount = 10;     // number of rows in the header
                int columnCount = 1;   // single column

                // Use fully qualified Aspose.Cells.Range to avoid ambiguity with System.Range
                Aspose.Cells.Range headerRange = worksheet.Cells.CreateRange(startRow, startColumn, rowCount, columnCount);

                // Apply the rotated style to the range
                headerRange.ApplyStyle(rotatedStyle, flag);

                // Save the workbook to verify the result
                string outputPath = "VerticalHeaderRotatedStyle.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
