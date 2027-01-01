using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Tables;   // Required for ListObject

namespace AsposeCellsTableCssIdDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Apply license if present
            const string licenseFile = "Aspose.Total.lic";
            if (File.Exists(licenseFile))
            {
                try
                {
                    var license = new License();
                    license.SetLicense(licenseFile);
                    Console.WriteLine("Aspose.Cells license applied.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to set license: {ex.Message}");
                }
            }

            // -------------------------------------------------
            // 1. Create workbook with a visible and a hidden sheet,
            //    each containing a table (ListObject).
            // -------------------------------------------------
            var workbook = new Workbook();

            // Visible sheet
            Worksheet visibleSheet = workbook.Worksheets[0];
            visibleSheet.Name = "VisibleSheet";
            PopulateSheetWithSampleData(visibleSheet);
            // Create a table on the visible sheet
            try
            {
                // Add a ListObject covering A1:C5 (5 rows, 3 columns) with headers
                int tableIndex = visibleSheet.ListObjects.Add(0, 0, 4, 2, true);
                ListObject visibleTable = visibleSheet.ListObjects[tableIndex];
                visibleTable.ShowHeaderRow = true; // ensure header row is treated as headers
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating visible table: {ex.Message}");
            }

            // Hidden sheet
            Worksheet hiddenSheet = workbook.Worksheets.Add("HiddenSheet");
            hiddenSheet.IsVisible = false;
            PopulateSheetWithSampleData(hiddenSheet);
            // Create a table on the hidden sheet
            try
            {
                int tableIndex = hiddenSheet.ListObjects.Add(0, 0, 4, 2, true);
                ListObject hiddenTable = hiddenSheet.ListObjects[tableIndex];
                hiddenTable.ShowHeaderRow = true;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating hidden table: {ex.Message}");
            }

            // -------------------------------------------------
            // 2. Export workbook to HTML, using SheetSet.Visible
            //    so only visible sheets are rendered.
            // -------------------------------------------------
            const string htmlPath = "WorkbookExport.html";
            var htmlOptions = new HtmlSaveOptions
            {
                SheetSet = SheetSet.Visible   // export only visible sheets
                // ExportTableStyle property is not required for this demo
            };

            try
            {
                // Save with options (format is inferred from HtmlSaveOptions)
                workbook.Save(htmlPath, htmlOptions);
                Console.WriteLine($"Workbook exported to HTML: {htmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during HTML export: {ex.Message}");
                return;
            }

            // -------------------------------------------------
            // 3. Verify that TableCssId‑prefixed styles exist only
            //    for the visible sheet.
            // -------------------------------------------------
            string htmlContent;
            try
            {
                if (!File.Exists(htmlPath))
                    throw new FileNotFoundException($"Generated HTML file not found: {htmlPath}");

                htmlContent = File.ReadAllText(htmlPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to read generated HTML: {ex.Message}");
                return;
            }

            // Count occurrences of TableCssId (e.g., TableCssId0, TableCssId1, …)
            int tableCssIdCount = Regex.Matches(htmlContent, @"TableCssId\d+").Count;
            Console.WriteLine($"TableCssId occurrences in HTML: {tableCssIdCount}");

            // Ensure hidden sheet name does NOT appear in the HTML
            bool hiddenSheetNameFound = htmlContent.Contains(hiddenSheet.Name);
            Console.WriteLine($"Hidden sheet name \"{hiddenSheet.Name}\" present in HTML? {hiddenSheetNameFound}");

            // Simple validation logic
            if (tableCssIdCount > 0 && !hiddenSheetNameFound)
                Console.WriteLine("Validation succeeded: TableCssId styles are generated only for visible sheets.");
            else
                Console.WriteLine("Validation failed: Unexpected TableCssId styles or hidden sheet content detected.");
        }

        // Helper: fills a worksheet with sample data suitable for a table.
        private static void PopulateSheetWithSampleData(Worksheet sheet)
        {
            // Header row
            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Category");
            sheet.Cells["C1"].PutValue("Price");

            // Data rows
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue("Fruit");
            sheet.Cells["C2"].PutValue(1.20);

            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue("Fruit");
            sheet.Cells["C3"].PutValue(0.80);

            sheet.Cells["A4"].PutValue("Carrot");
            sheet.Cells["B4"].PutValue("Vegetable");
            sheet.Cells["C4"].PutValue(0.50);

            sheet.Cells["A5"].PutValue("Broccoli");
            sheet.Cells["B5"].PutValue("Vegetable");
            sheet.Cells["C5"].PutValue(1.00);
        }
    }
}