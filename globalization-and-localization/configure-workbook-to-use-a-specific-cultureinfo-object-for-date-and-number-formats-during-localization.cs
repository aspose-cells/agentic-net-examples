// Title: How to set a specific CultureInfo for number and date localization in an Aspose.Cells workbook using C#
// Common Searches: Aspose.Cells set workbook culture to German for number formatting in C# | C# example of applying CultureInfo to Aspose.Cells workbook settings | localize Excel date format with Aspose.Cells CultureCustom property | format numbers with German locale in Aspose.Cells workbook | save localized workbook as XLSX using Aspose.Cells and CultureInfo | use CultureInfo to control Excel cell formatting in Aspose.Cells .NET
// Tags: Aspose.Cells workbook cultureinfo configuration | number formatting with locale in Aspose.Cells | date formatting using CultureCustom Aspose.Cells | German locale Excel export Aspose.Cells | custom style culture‑dependent format Aspose.Cells | Aspose.Cells save localized workbook xlsx

using System;
using System.Globalization;
using Aspose.Cells;

namespace AsposeCellsCultureDemo
{
    // The sample creates a new Aspose.Cells Workbook, assigns a German CultureInfo to workbook.Settings.CultureInfo, applies custom numeric and date styles that respect the culture, demonstrates the CultureCustom property translating format patterns, and saves the localized workbook as LocalizedWorkbook.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // ------------------------------------------------------------
                // 1. Configure the workbook to use a specific CultureInfo.
                //    This will affect number and date formatting throughout
                //    the workbook unless overridden by a style.
                // ------------------------------------------------------------
                // Example: German (Germany) culture
                CultureInfo germanCulture = new CultureInfo("de-DE");
                workbook.Settings.CultureInfo = germanCulture;

                Console.WriteLine($"Workbook culture set to: {workbook.Settings.CultureInfo.Name}");

                // ------------------------------------------------------------
                // 2. Demonstrate number formatting with the configured culture.
                // ------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Put a numeric value
                Cell numberCell = cells["A1"];
                numberCell.PutValue(1234567.89);

                // Create a style with a generic custom format
                Style numberStyle = workbook.CreateStyle();
                numberStyle.Custom = "#,##0.00";

                // Apply the style to the cell
                numberCell.SetStyle(numberStyle);

                // The string representation will use the German number format
                Console.WriteLine($"Formatted number (A1) with German culture: {numberCell.StringValue}");

                // ------------------------------------------------------------
                // 3. Demonstrate date formatting with the configured culture.
                // ------------------------------------------------------------
                Cell dateCell = cells["A2"];
                DateTime sampleDate = new DateTime(2023, 12, 31, 15, 45, 0);
                dateCell.PutValue(sampleDate);

                // Create a style with a generic date format
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Custom = "dd MMMM yyyy";

                // Apply the style to the cell
                dateCell.SetStyle(dateStyle);

                // The string representation will use the German date format
                Console.WriteLine($"Formatted date (A2) with German culture: {dateCell.StringValue}");

                // ------------------------------------------------------------
                // 4. Show CultureCustom conversion for a custom format.
                // ------------------------------------------------------------
                // Define a custom format that contains culture‑dependent symbols
                Style cultureStyle = workbook.CreateStyle();
                cultureStyle.Custom = "yyyy-MM-dd hh:mm:ss ddd dddd MMM MMMM";

                // CultureCustom will translate the pattern according to the workbook's culture
                Console.WriteLine($"Original custom format: {cultureStyle.Custom}");
                Console.WriteLine($"CultureCustom (German)   : {cultureStyle.CultureCustom}");

                // Apply the culture‑adjusted format to a cell
                Cell cultureCell = cells["A3"];
                cultureCell.PutValue(sampleDate);
                cultureCell.SetStyle(cultureStyle);
                Console.WriteLine($"Formatted date with CultureCustom (A3): {cultureCell.StringValue}");

                // ------------------------------------------------------------
                // 5. Save the workbook to verify the result.
                // ------------------------------------------------------------
                string outputPath = "LocalizedWorkbook.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
