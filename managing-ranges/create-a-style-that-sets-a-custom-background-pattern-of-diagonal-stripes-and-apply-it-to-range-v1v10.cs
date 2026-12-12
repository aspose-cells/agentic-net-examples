// Title: Create and apply a diagonal stripe background style to range V1:V10 using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set diagonal stripe background pattern for a specific cell range | Apply custom style with foreground and background colors to cells V1 through V10 in Aspose.Cells | C# example of using StyleFlag to apply a diagonal stripe pattern in an Excel workbook | How to use BackgroundType.DiagonalStripe with Aspose.Cells to format cells | Create a style with diagonal stripes and apply it to column V in Aspose.Cells .NET
// Tags: diagonal stripe pattern style Aspose.Cells | apply style to specific cell range Aspose.Cells | StyleFlag All property Aspose.Cells | BackgroundType.DiagonalStripe usage C# | custom foreground/background colors Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsBackgroundPatternDemo
{
    // The sample creates a new workbook, defines a style with BackgroundType.DiagonalStripe, sets a blue foreground and light‑yellow background, configures a StyleFlag with All=true, selects the range V1:V10, applies the style to that range, and saves the workbook as DiagonalStripe_V1_V10.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Create a style with a diagonal stripe background pattern
                // ------------------------------------------------------------
                Style diagonalStripeStyle = workbook.CreateStyle();

                // Set the background pattern to diagonal stripes
                diagonalStripeStyle.Pattern = BackgroundType.DiagonalStripe;

                // Define the colors used by the pattern
                diagonalStripeStyle.ForegroundColor = Color.FromArgb(255, 0, 120, 215); // blue stripe
                diagonalStripeStyle.BackgroundColor = Color.FromArgb(255, 255, 255, 204); // light yellow

                // ------------------------------------------------------------
                // 2. Create a StyleFlag indicating which style attributes to apply
                // ------------------------------------------------------------
                StyleFlag flag = new StyleFlag
                {
                    // Apply all style attributes (including pattern and colors)
                    All = true
                };

                // ------------------------------------------------------------
                // 3. Get the target range V1:V10
                // ------------------------------------------------------------
                Aspose.Cells.Range targetRange = worksheet.Cells.CreateRange("V1:V10");

                // ------------------------------------------------------------
                // 4. Apply the style to the range using the flag
                // ------------------------------------------------------------
                targetRange.ApplyStyle(diagonalStripeStyle, flag);

                // ------------------------------------------------------------
                // 5. Save the workbook to verify the result
                // ------------------------------------------------------------
                string outputPath = "DiagonalStripe_V1_V10.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
