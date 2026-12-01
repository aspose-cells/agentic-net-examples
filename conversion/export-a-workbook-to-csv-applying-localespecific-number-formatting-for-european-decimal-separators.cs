// Title: Export an Aspose.Cells workbook to CSV using German locale number formatting in C#
// Common Searches: c# aspnet export workbook to csv with comma decimal separator | aspocells set cultureinfo de-de for csv export | apply custom number format #,##0.00 before saving as csv using Aspose.Cells | how to generate CSV with European number format using Aspose.Cells C# | save workbook as csv respecting German locale settings in .NET
// Tags: export workbook to CSV with locale-specific number format | configure workbook Settings.CultureInfo for CSV generation | apply custom number format #,##0.00 in Aspose.Cells | use Range.ApplyStyle for number formatting before CSV save | Aspose.Cells CSV export using German (de-DE) culture

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

// The example creates an Aspose.Cells workbook, fills cells with numeric data, applies a custom number format "#,##0.00" to use a comma as the decimal separator, sets the workbook's CultureInfo to "de-DE" so the CSV writer follows German conventions, and saves the file as a CSV named "output_europe.csv".
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and access the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // 2. Populate some numeric data that will be exported.
            sheet.Cells["A1"].PutValue(1234.56);   // will become 1 234,56 in German locale
            sheet.Cells["A2"].PutValue(98765.43);
            sheet.Cells["A3"].PutValue(0.75);
            sheet.Cells["B1"].PutValue("Sample text"); // non‑numeric column

            // 3. Apply a custom number format that uses a comma as decimal separator.
            //    The format "#,##0.00" respects the culture's decimal separator.
            Style numberStyle = workbook.CreateStyle();
            numberStyle.Custom = "#,##0.00";

            // Apply the style only to the number format (not other attributes)
            StyleFlag flag = new StyleFlag { NumberFormat = true };
            Aspose.Cells.Range dataRange = sheet.Cells.CreateRange(0, 0, 3, 1); // A1:A3
            dataRange.ApplyStyle(numberStyle, flag);

            // 4. Set the workbook's culture to a European locale (e.g., German).
            //    This makes the CSV writer use ',' as the decimal separator.
            workbook.Settings.CultureInfo = new CultureInfo("de-DE");

            // 5. Save the workbook as CSV.
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "output_europe.csv");
            workbook.Save(outputPath, SaveFormat.Csv);

            Console.WriteLine("Workbook successfully exported to CSV with European number formatting:");
            Console.WriteLine(outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during CSV export:");
            Console.WriteLine(ex.Message);
        }
    }
}
