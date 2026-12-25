using System;
using System.Globalization;
using Aspose.Cells;

namespace CustomGlobalizationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "CustomGlobalizationDemo.xlsx";

            try
            {
                // Create a new workbook
                var workbook = new Workbook();

                // Ensure we have at least two worksheets
                Worksheet sheetEn = workbook.Worksheets[0];
                sheetEn.Name = "English_US";

                Worksheet sheetFr = workbook.Worksheets.Add("French_FR");

                // -------------------------------------------------
                // Set workbook culture (applies to the whole workbook)
                // -------------------------------------------------
                workbook.Settings.CultureInfo = new CultureInfo("en-US");

                // -------------------------------------------------
                // Populate data in the English worksheet
                // -------------------------------------------------
                sheetEn.Cells["A1"].PutValue("Date");
                sheetEn.Cells["B1"].PutValue("Number");
                sheetEn.Cells["A2"].PutValue(DateTime.Now);
                sheetEn.Cells["B2"].PutValue(12345.6789);

                // Apply English date format (m/d/yyyy)
                Style styleEnDate = sheetEn.Cells["A2"].GetStyle();
                styleEnDate.Number = 14; // Built‑in format "m/d/yyyy"
                sheetEn.Cells["A2"].SetStyle(styleEnDate);

                // Apply English number format with '.' as decimal separator
                Style styleEnNumber = sheetEn.Cells["B2"].GetStyle();
                styleEnNumber.Custom = "#,##0.00"; // Uses '.' for decimal in en-US culture
                sheetEn.Cells["B2"].SetStyle(styleEnNumber);

                // -------------------------------------------------
                // Populate data in the French worksheet
                // -------------------------------------------------
                sheetFr.Cells["A1"].PutValue("Date");
                sheetFr.Cells["B1"].PutValue("Number");
                sheetFr.Cells["A2"].PutValue(DateTime.Now);
                sheetFr.Cells["B2"].PutValue(12345.6789);

                // Apply French date format (dd/MM/yyyy)
                Style styleFrDate = sheetFr.Cells["A2"].GetStyle();
                styleFrDate.Custom = "dd/MM/yyyy";
                sheetFr.Cells["A2"].SetStyle(styleFrDate);

                // Apply French number format with ',' as decimal separator and space as thousands separator
                Style styleFrNumber = sheetFr.Cells["B2"].GetStyle();
                styleFrNumber.Custom = "# ##0,00";
                sheetFr.Cells["B2"].SetStyle(styleFrNumber);

                // -------------------------------------------------
                // Save the workbook
                // -------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file and verify that each worksheet uses its own localization settings:");
                Console.WriteLine("- English_US: '.' as decimal separator, 'm/d/yyyy' date format.");
                Console.WriteLine("- French_FR: ',' as decimal separator, 'dd/MM/yyyy' date format.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}