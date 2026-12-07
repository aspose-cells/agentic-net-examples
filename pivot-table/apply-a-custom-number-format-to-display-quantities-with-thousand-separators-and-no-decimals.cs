// Title: How to apply a custom number format "#,##0" with thousand separators and no decimals to a column using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set custom number format "#,##0" for a column | format Excel cells with thousand separators using Aspose.Cells .NET | apply number format without decimals to a range in Aspose.Cells | C# example of StyleFlag to change only number format in Aspose.Cells | save workbook with integer formatting using Aspose.Cells
// Tags: Aspose.Cells custom numeric pattern application | StyleFlag number format configuration | Excel column formatting thousand separators | Aspose.Cells range style application | C# workbook save with integer format

using System;
using Aspose.Cells;

// The example creates a new workbook, writes several quantity values into column A, defines a style with the custom number format "#,##0" to display thousand separators and no decimal places, applies this style to the populated range using a StyleFlag that targets only the number format, and saves the workbook as FormattedQuantities.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate some sample quantity values
            double[] quantities = { 1234, 56789, 1234567, 0, 42 };
            for (int i = 0; i < quantities.Length; i++)
            {
                // Put raw numeric value (no formatting yet)
                sheet.Cells[i, 0].PutValue(quantities[i]);
            }

            // Create a style with a custom number format: thousand separators, no decimals
            Style style = workbook.CreateStyle();
            style.Custom = "#,##0";

            // Prepare a StyleFlag to apply only the number format
            StyleFlag flag = new StyleFlag();
            flag.NumberFormat = true;

            // Apply the style to the range containing the quantities (column A)
            Aspose.Cells.Range range = sheet.Cells.CreateRange(0, 0, quantities.Length, 1);
            range.ApplyStyle(style, flag);

            // Save the workbook to a file
            string outputPath = "FormattedQuantities.xlsx";
            workbook.Save(outputPath);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            Console.WriteLine("Applied custom number format '#,##0' to display quantities with thousand separators and no decimals.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
