// Title: How to apply locale‑specific currency formatting to smart‑marker columns using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# apply culture‑specific currency format to smart marker column | set custom number format for currency values in Excel using WorkbookDesigner and CultureInfo | generate locale‑aware Excel report with smart markers and currency symbols in .NET | format smart marker amount cells with German and US currency symbols using Aspose.Cells | use CultureInfo to create custom number format for smart marker data in C#
// Tags: smart marker currency formatting Aspose.Cells | locale specific number format C# | WorkbookDesigner custom number format | Excel currency symbol CultureInfo | apply custom format to column B Aspose.Cells

using System;
using System.Data;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSmartMarkerCurrencyDemo
{
    // The example creates an Excel template with smart markers for product and amount, fills it from a DataTable, and processes the template twice—once for the en‑US culture and once for de‑DE. For each run it builds a custom number‑format string using the culture's currency symbol, group separator, and decimal separator, then applies that format to the amount column (B) via WorkbookDesigner before saving the locale‑specific reports.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a template workbook that contains a smart marker.
                // -----------------------------------------------------------------
                string templatePath = "CurrencyTemplate.xlsx";
                CreateTemplateWorkbook(templatePath);

                // -----------------------------------------------------------------
                // 2. Prepare sample data source (DataTable) with currency values.
                // -----------------------------------------------------------------
                DataTable dt = new DataTable("Sales");
                dt.Columns.Add("Product", typeof(string));
                dt.Columns.Add("Amount", typeof(double));

                dt.Rows.Add("Laptop", 1249.99);
                dt.Rows.Add("Smartphone", 799.5);
                dt.Rows.Add("Tablet", 450.75);

                // -----------------------------------------------------------------
                // 3. Process the smart marker for US locale (en-US).
                // -----------------------------------------------------------------
                string usOutput = "CurrencyReport_US.xlsx";
                ProcessSmartMarker(templatePath, usOutput, dt, new CultureInfo("en-US"));

                // -----------------------------------------------------------------
                // 4. Process the smart marker for German locale (de-DE).
                // -----------------------------------------------------------------
                string deOutput = "CurrencyReport_DE.xlsx";
                ProcessSmartMarker(templatePath, deOutput, dt, new CultureInfo("de-DE"));

                Console.WriteLine("Smart marker processing completed successfully.");
                Console.WriteLine($"US report saved as: {usOutput}");
                Console.WriteLine($"German report saved as: {deOutput}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">Path where the template will be saved.</param>
        private static void CreateTemplateWorkbook(string filePath)
        {
            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Name = "Report";

                // Header row.
                ws.Cells["A1"].PutValue("Product");
                ws.Cells["B1"].PutValue("Amount");

                // Smart marker row – the & symbol denotes a smart marker.
                ws.Cells["A2"].PutValue("&=Sales.Product");
                ws.Cells["B2"].PutValue("&=Sales.Amount");

                // Save the template.
                wb.Save(filePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create template workbook: {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Processes the smart marker template, fills it with data, and applies a locale‑specific
        /// custom number format to the currency column.
        /// </summary>
        /// <param name="templatePath">Path to the template workbook.</param>
        /// <param name="outputPath">Path where the processed workbook will be saved.</param>
        /// <param name="dataSource">DataTable containing the data.</param>
        /// <param name="culture">CultureInfo representing the target locale.</param>
        private static void ProcessSmartMarker(string templatePath, string outputPath, DataTable dataSource, CultureInfo culture)
        {
            try
            {
                // Ensure the template file exists.
                if (!File.Exists(templatePath))
                {
                    Console.WriteLine($"Template file not found: {templatePath}");
                    return;
                }

                // Load the template.
                Workbook wb = new Workbook(templatePath);
                Worksheet ws = wb.Worksheets[0];

                // Set up the smart marker designer.
                WorkbookDesigner designer = new WorkbookDesigner(wb);
                designer.SetDataSource(dataSource);
                designer.Process(); // Expands the smart markers.

                // Determine the range that contains the filled data.
                int startRow = 1; // zero‑based index for row 2 (first data row)
                int endRow = startRow + dataSource.Rows.Count - 1;

                // Build a locale‑specific custom number format.
                string currencySymbol = culture.NumberFormat.CurrencySymbol;
                string groupSeparator = culture.NumberFormat.NumberGroupSeparator;
                string decimalSeparator = culture.NumberFormat.NumberDecimalSeparator;

                // Base pattern uses invariant separators.
                string formatPattern = $"{currencySymbol}#,##0.00";

                // Replace separators according to the culture.
                if (groupSeparator != ",")
                    formatPattern = formatPattern.Replace(",", groupSeparator);
                if (decimalSeparator != ".")
                    formatPattern = formatPattern.Replace(".", decimalSeparator);

                // Apply the custom number format only to the amount cells (column B).
                StyleFlag flag = new StyleFlag { NumberFormat = true };

                for (int row = startRow; row <= endRow; row++)
                {
                    Cell amountCell = ws.Cells[row, 1]; // Column B (index 1)
                    Style style = amountCell.GetStyle();
                    style.Custom = formatPattern;
                    amountCell.SetStyle(style, flag);
                }

                // Save the processed workbook.
                wb.Save(outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing smart marker for '{outputPath}': {ex.Message}");
                throw;
            }
        }
    }
}
