// Title: How to apply a custom number format with thousand separators and parentheses for negative values using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set custom number format '#,##0;(#,##0)' for a cell range | C# apply thousand separator and parentheses to negative numbers using Aspose.Cells | Use StyleFlag to change only the number format of a range in Aspose.Cells | Create custom numeric style with parentheses for negatives in Aspose.Cells .NET | Apply custom number format to multiple cells in an Aspose.Cells workbook
// Tags: custom number format with thousand separator Aspose.Cells | negative numbers parentheses format Aspose.Cells | StyleFlag number format application C# | apply custom numeric style to cell range Aspose.Cells | Excel style pattern #,##0;(#,##0) in Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a workbook, writes positive, negative, and zero values to cells A1‑A3, defines a custom number format '#,##0;(#,##0)' that adds thousand separators and encloses negatives in parentheses, uses a StyleFlag to apply only the number format to the range, and saves the file as CustomNumberFormat.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate some cells with positive, negative and zero values
            sheet.Cells["A1"].PutValue(12345);   // Positive number
            sheet.Cells["A2"].PutValue(-6789);   // Negative number
            sheet.Cells["A3"].PutValue(0);       // Zero

            // Define a custom number format:
            //   - Thousand separator
            //   - Parentheses for negative numbers
            //   - Default formatting for zero
            Style customStyle = workbook.CreateStyle();
            customStyle.Custom = "#,##0;(#,##0)";

            // Use StyleFlag to apply only the number format part of the style
            StyleFlag flag = new StyleFlag();
            flag.NumberFormat = true;

            // Apply the custom style to the range A1:A3
            Aspose.Cells.Range range = sheet.Cells.CreateRange("A1", "A3");
            range.ApplyStyle(customStyle, flag);

            // Save the workbook to a file
            string outputFile = "CustomNumberFormat.xlsx";
            workbook.Save(outputFile);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
