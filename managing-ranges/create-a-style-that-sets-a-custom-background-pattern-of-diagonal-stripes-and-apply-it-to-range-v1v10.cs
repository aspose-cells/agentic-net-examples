// Title: Create and apply a diagonal stripe background style to range V1:V10 using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set diagonal stripe pattern for a specific range | Apply custom background style to cells V1 through V10 in a .NET workbook | Create style with BackgroundType.DiagonalStripe and use ApplyStyle on a range | How to use CreateRange and ApplyStyle to format cells in Aspose.Cells | Set black diagonal stripes on yellow fill for a column in Aspose.Cells
// Tags: diagonal stripe style Aspose.Cells | apply style to specific range C# | BackgroundType.DiagonalStripe pattern | CreateRange V1 V10 Aspose.Cells | Workbook.Save Excel workbook Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsDiagonalStripeExample
{
    // The example creates a new workbook, defines a style with a diagonal stripe pattern (black stripes on a yellow fill), creates the cell range V1:V10, applies the custom style to that range, and saves the workbook as DiagonalStripe_V1_V10.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Create a new style and set diagonal stripe pattern
                Style diagonalStripeStyle = workbook.CreateStyle();
                diagonalStripeStyle.Pattern = BackgroundType.DiagonalStripe;
                diagonalStripeStyle.ForegroundColor = Color.Black;   // Stripe color
                diagonalStripeStyle.BackgroundColor = Color.Yellow; // Base fill color

                // Create the target range V1:V10 (use var to avoid ambiguity with System.Range)
                var targetRange = worksheet.Cells.CreateRange("V1", "V10");

                // Apply the style to the entire range
                targetRange.ApplyStyle(diagonalStripeStyle, null);

                // Save the workbook
                string outputPath = "DiagonalStripe_V1_V10.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
