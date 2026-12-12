// Title: How to create a union range for B2:B10 and F2:F10 and apply a light‑yellow fill with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# create union range B2:B10,F2:F10 and set background color | Apply solid light yellow style to non‑contiguous cells using WorksheetCollection.CreateUnionRange | C# code to highlight multiple columns in Excel with Aspose.Cells union range | Set style flag for union range formatting in Aspose.Cells .NET | Save workbook after styling union range with Aspose.Cells
// Tags: WorksheetCollection.CreateUnionRange styling example | light yellow fill for union range Aspose.Cells | noncontiguous range background formatting .NET | union range style flag usage Aspose.Cells | export styled union range to XLSX

using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsUnionRangeDemo
{
    // The sample creates a new workbook, defines a union range that combines cells B2:B10 and F2:F10 on the first worksheet, builds a style with a solid light‑yellow fill, applies the style to the entire union range using a StyleFlag that enables all attributes, assigns a sample value to the range, and saves the workbook as UnionRangeYellowFill.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook with a default worksheet
                Workbook workbook = new Workbook();

                // Get the worksheet collection
                WorksheetCollection worksheets = workbook.Worksheets;

                // Create a union range that combines B2:B10 and F2:F10 on the first worksheet (index 0)
                UnionRange unionRange = worksheets.CreateUnionRange("B2:B10,F2:F10", 0);

                // Create a style with a solid light yellow fill
                Style fillStyle = workbook.CreateStyle();
                fillStyle.Pattern = BackgroundType.Solid;
                fillStyle.ForegroundColor = Color.LightYellow;

                // Apply the style to the entire union range
                // Using StyleFlag.All ensures all style attributes (including fill) are applied
                StyleFlag flag = new StyleFlag { All = true };
                unionRange.ApplyStyle(fillStyle, flag);

                // Optionally, set a value to verify the range is correctly addressed
                unionRange.Value = "Highlighted";

                // Save the workbook to a file
                string outputPath = "UnionRangeYellowFill.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
