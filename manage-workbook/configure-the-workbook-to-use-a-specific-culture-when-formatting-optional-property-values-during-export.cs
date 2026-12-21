// Title: Set workbook culture to German in Aspose.Cells and export culture‑aware XLSX, CSV, and PDF with C#
// Common Searches: C# code to configure Aspose.Cells workbook for German (de-DE) locale before saving | Export CSV from Aspose.Cells with comma decimal separator using German culture settings | Apply a custom number format with currency symbol that respects workbook culture in Aspose.Cells | How to format dates in German language when saving an Aspose.Cells workbook to PDF | Retrieve the CultureCustom value after assigning a culture to an Aspose.Cells workbook
// Tags: de-DE culture configuration Aspose.Cells | culture‑aware number format style Aspose.Cells | export workbook to CSV with locale decimal separator | German date format style Aspose.Cells | Style.CultureCustom property usage | save workbook as PDF with localized formatting

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

// The example creates a Workbook, sets Settings.CultureInfo to "de-DE" to enable German‑specific number and date formatting, defines custom styles that adapt to the culture via Style.CultureCustom, applies them to cells, and saves the file as XLSX, CSV (with comma as decimal separator), and PDF, demonstrating locale‑aware export in C#.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and configure its culture to German (de-DE)
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();

            // Set the workbook's culture to German. This influences number
            // formatting, date formatting, and the CultureCustom property.
            workbook.Settings.CultureInfo = new CultureInfo("de-DE");

            // Verify that the culture is set correctly
            Console.WriteLine("Workbook culture set to: " +
                workbook.Settings.CultureInfo.Name);

            // -----------------------------------------------------------------
            // 2. Populate the first worksheet with sample data
            // -----------------------------------------------------------------
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Price");
            cells["C1"].PutValue("Date");

            // Data rows
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(1.99); // will be formatted with German decimal separator
            cells["C2"].PutValue(new DateTime(2023, 12, 31));

            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(0.75);
            cells["C3"].PutValue(new DateTime(2024, 1, 15));

            // -----------------------------------------------------------------
            // 3. Apply a culture‑aware number format using Style.CultureCustom
            // -----------------------------------------------------------------
            // Create a style that shows two decimal places and uses the
            // culture‑dependent thousand separator.
            Style priceStyle = workbook.CreateStyle();
            priceStyle.Custom = "#,##0.00 €"; // custom format (currency symbol will stay, separators adapt)
            // The CultureCustom property reflects the format after culture conversion
            Console.WriteLine("Original Custom format: " + priceStyle.Custom);
            Console.WriteLine("CultureCustom after applying culture: " + priceStyle.CultureCustom);

            // Apply the style to the price column
            for (int row = 1; row <= 2; row++)
            {
                cells[row, 1].SetStyle(priceStyle);
            }

            // Apply a date format that is also culture‑dependent
            Style dateStyle = workbook.CreateStyle();
            dateStyle.Custom = "dd MMMM yyyy"; // e.g., "31 Dezember 2023" in German
            Console.WriteLine("Date Custom format: " + dateStyle.Custom);
            Console.WriteLine("Date CultureCustom: " + dateStyle.CultureCustom);

            for (int row = 1; row <= 2; row++)
            {
                cells[row, 2].SetStyle(dateStyle);
            }

            // -----------------------------------------------------------------
            // 4. Export the workbook to Excel (XLSX) and CSV to demonstrate culture‑aware formatting
            // -----------------------------------------------------------------
            string outputDir = Path.Combine(Environment.CurrentDirectory, "Output");
            Directory.CreateDirectory(outputDir);

            string xlsxPath = Path.Combine(outputDir, "CultureExport.xlsx");
            workbook.Save(xlsxPath, SaveFormat.Xlsx);
            Console.WriteLine("Workbook saved as XLSX: " + xlsxPath);

            // CSV export – the decimal separator will be a comma because of German culture
            string csvPath = Path.Combine(outputDir, "CultureExport.csv");
            workbook.Save(csvPath, SaveFormat.Csv);
            Console.WriteLine("Workbook saved as CSV (culture‑aware): " + csvPath);

            // -----------------------------------------------------------------
            // 5. Optional: Export to PDF to see formatted values in a fixed layout
            // -----------------------------------------------------------------
            string pdfPath = Path.Combine(outputDir, "CultureExport.pdf");
            workbook.Save(pdfPath, SaveFormat.Pdf);
            Console.WriteLine("Workbook saved as PDF: " + pdfPath);

            // -----------------------------------------------------------------
            // 6. Read back the CSV file to show the actual content (for verification)
            // -----------------------------------------------------------------
            Console.WriteLine("\n--- CSV Content Preview ---");
            string[] csvLines = File.ReadAllLines(csvPath);
            foreach (string line in csvLines)
            {
                Console.WriteLine(line);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
            Console.WriteLine("StackTrace: " + ex.StackTrace);
        }
    }
}
