// Title: Apply thin black borders to cells N5 through N15 using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set thin borders on a specific cell range | How to apply only border formatting to N5:N15 in an Excel workbook with Aspose.Cells | Using StyleFlag to apply border style to a range in Aspose.Cells for .NET | Create and apply a custom border style to a column range with Aspose.Cells C# | Apply thin black borders to a range without affecting other cell styles Aspose.Cells
// Tags: apply thin border style Aspose.Cells C# | StyleFlag border-only application Aspose.Cells | define range N5:N15 Aspose.Cells | custom cell border formatting .NET | Excel workbook border styling Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsStyleExample
{
    // The example creates a new workbook, defines a Style with thin black borders on all sides, uses a StyleFlag to limit the change to borders only, creates the cell range N5:N15, applies the border style to that range, and saves the file as StyledRange_N5_N15.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to save the resulting workbook
            string outputPath = "StyledRange_N5_N15.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Create a Style object and configure thin borders on all sides
                // ------------------------------------------------------------
                Style borderStyle = workbook.CreateStyle();

                // Set thin border for each side and optional black color
                borderStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
                borderStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                borderStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
                borderStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;

                borderStyle.Borders[BorderType.TopBorder].Color = Color.Black;
                borderStyle.Borders[BorderType.BottomBorder].Color = Color.Black;
                borderStyle.Borders[BorderType.LeftBorder].Color = Color.Black;
                borderStyle.Borders[BorderType.RightBorder].Color = Color.Black;

                // ------------------------------------------------------------
                // 2. Create a StyleFlag to indicate that only border settings should be applied
                // ------------------------------------------------------------
                StyleFlag flag = new StyleFlag
                {
                    Borders = true // Enable border application
                };

                // ------------------------------------------------------------
                // 3. Define the target range N5:N15 and apply the style
                // ------------------------------------------------------------
                // Create the range object using the address string
                var targetRange = worksheet.Cells.CreateRange("N5:N15");

                // Apply the style with the flag to the entire range
                targetRange.ApplyStyle(borderStyle, flag);

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
