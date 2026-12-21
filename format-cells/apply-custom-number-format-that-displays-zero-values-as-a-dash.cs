// Title: Apply a custom number format in Aspose.Cells for .NET that displays zero values as a dash
// Common Searches: Aspose.Cells C# custom number format to show zero as a dash | How to set zero display character in Excel using Aspose.Cells .NET | Apply number format pattern "#,##0;-#,##0;-" to a range with Aspose.Cells | Using StyleFlag to change only number format in Aspose.Cells workbook | Create Excel file with dash for zero values using Aspose.Cells API
// Tags: custom number format zero dash Aspose.Cells | apply style to cell range Aspose.Cells C# | StyleFlag number format only Aspose.Cells | Excel dash for zero values .NET | Aspose.Cells number format pattern example

using System;
using Aspose.Cells;

// The example creates a workbook, writes positive, negative and zero values to cells A1‑A5, defines a custom number format "#,##0;-#,##0;-" that renders zeros as a dash, applies the format to the range using a StyleFlag that targets only the number format, and saves the file as CustomZeroDash.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate some test values, including zeros.
            cells["A1"].PutValue(12345);   // positive
            cells["A2"].PutValue(0);       // zero
            cells["A3"].PutValue(-987);    // negative
            cells["A4"].PutValue(0.0);     // zero as double
            cells["A5"].PutValue(456.78);  // positive with decimals

            // Create a style and set a custom number format.
            // Format: positive;negative;zero (zero displayed as a dash).
            Style customStyle = workbook.CreateStyle();
            customStyle.SetCustom("#,##0;-#,##0;-", false);

            // Prepare a StyleFlag to apply only the number format.
            StyleFlag flag = new StyleFlag();
            flag.NumberFormat = true;

            // Apply the style to the range A1:A5.
            // Use fully qualified name to avoid ambiguity with System.Range.
            Aspose.Cells.Range range = cells.CreateRange("A1", "A5");
            range.ApplyStyle(customStyle, flag);

            // Save the workbook.
            string outputPath = "CustomZeroDash.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
