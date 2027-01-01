// Title: How to format negative percentages in red with a minus sign using a custom number format in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# custom number format red negative percentage | apply red color to negative percentages in Excel with Aspose.Cells .NET | set custom percentage format 0.00%;[Red]-0.00% using Aspose.Cells | range style number format only Aspose.Cells C# example | display negative percentages in red and with minus sign in Excel via Aspose.Cells
// Tags: Aspose.Cells custom number format for percentages | negative percentage red style C# | ApplyStyle with StyleFlag NumberFormat Aspose.Cells | StyleFlag NumberFormat property usage | Excel format string 0.00%;[Red]-0.00% example

using System;
using System.IO;
using Aspose.Cells;

// The example creates a workbook, writes positive and negative decimal values, defines a custom style with the format "0.00%;[Red]-0.00%" to show negative percentages in red with a minus sign, applies the style only to the number format of cells A1:A2 using StyleFlag, adjusts column width, and saves the file as CustomNegativePercentage.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample decimal values
            // A1 = 12.34% (0.1234), A2 = -5.67% (-0.0567)
            sheet.Cells["A1"].PutValue(0.1234);
            sheet.Cells["A2"].PutValue(-0.0567);

            // Create a custom style for percentage formatting
            // Positive numbers: 0.00%
            // Negative numbers: red color, minus sign, 0.00%
            Style customStyle = workbook.CreateStyle();
            customStyle.Custom = "0.00%;[Red]-0.00%";

            // Apply only the number format (other style aspects stay unchanged)
            StyleFlag flag = new StyleFlag { NumberFormat = true };

            // Apply the style to the range A1:A2 (use fully qualified Aspose.Cells.Range)
            Aspose.Cells.Range range = sheet.Cells.CreateRange("A1:A2");
            range.ApplyStyle(customStyle, flag);

            // Adjust column width for visibility
            sheet.Cells.SetColumnWidth(0, 15);

            // Ensure the output directory exists
            string outputPath = "CustomNegativePercentage.xlsx";
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
