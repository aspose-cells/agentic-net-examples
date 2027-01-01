// Title: Apply a custom percentage number format with a leading plus sign for positive values using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# custom number format for positive percentages with plus sign | How to set positive;negative;zero sections in Excel number format using Aspose.Cells | Apply a custom percentage format to a cell range in Aspose.Cells .NET | Using StyleFlag to apply only number format in Aspose.Cells C# | Save workbook with custom percentage format as .xlsx using Aspose.Cells
// Tags: custom percentage number format Aspose.Cells | positive sign number format C# | apply style flag numberformat Aspose.Cells | range formatting custom style Aspose.Cells | save workbook as xlsx Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new workbook, writes decimal values to cells A1‑A3, defines a custom number format '+0.00%;-0.00%;0.00%' that adds a leading plus sign to positive percentages, applies the format to the range using a StyleFlag that targets only number formatting, and saves the file as CustomPercentageFormat.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate cells with percentage values (as decimal fractions)
            cells["A1"].PutValue(0.1234);   // 12.34%
            cells["A2"].PutValue(-0.0567);  // -5.67%
            cells["A3"].PutValue(0.0);      // 0%

            // Define a custom number format that shows a leading plus sign for positive percentages
            // Format sections: positive;negative;zero
            Style customStyle = workbook.CreateStyle();
            customStyle.Custom = "+0.00%;-0.00%;0.00%";

            // Apply only the number format part of the style to the target range
            StyleFlag styleFlag = new StyleFlag();
            styleFlag.NumberFormat = true;

            // Create a range covering A1:A3 and apply the style
            Aspose.Cells.Range range = cells.CreateRange("A1", "A3");
            range.ApplyStyle(customStyle, styleFlag);

            // Save the workbook to a file
            string outputPath = "CustomPercentageFormat.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
