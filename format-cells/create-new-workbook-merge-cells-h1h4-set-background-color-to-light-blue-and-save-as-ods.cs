// Title: Merge cells H1:H4, apply a light‑blue background, and save the workbook as ODS with Aspose.Cells for .NET
// Common Searches: how to merge a vertical range of cells and fill it with a color using Aspose.Cells in C# | saving a workbook with merged cells to ODS format with Aspose.Cells for .NET | apply a solid light blue background to a merged cell range in Aspose.Cells C# example | Aspose.Cells C# code to create a style, merge cells H1 to H4 and export as ODS
// Tags: merge cells H1:H4 Aspose.Cells | light blue fill merged range C# | save workbook as ODS Aspose.Cells | create solid background style Aspose.Cells | apply style to merged cells C#

using System;
using System.Drawing;
using Aspose.Cells;

// The sample creates a new Workbook, merges cells H1 through H4 on the first worksheet, defines a solid light‑blue background style, applies the style to the merged range, and saves the workbook in ODS format.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Define and merge the range H1:H4
            Aspose.Cells.Range mergedRange = sheet.Cells.CreateRange("H1", "H4");
            mergedRange.Merge();

            // Create a style with light blue background
            Style style = workbook.CreateStyle();
            style.BackgroundColor = Color.LightBlue;
            style.Pattern = BackgroundType.Solid;

            // Apply the style to the merged range
            StyleFlag flag = new StyleFlag { All = true };
            mergedRange.ApplyStyle(style, flag);

            // Save the workbook as ODS
            string outputPath = "MergedCellsLightBlue.ods";
            workbook.Save(outputPath, SaveFormat.Ods);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
