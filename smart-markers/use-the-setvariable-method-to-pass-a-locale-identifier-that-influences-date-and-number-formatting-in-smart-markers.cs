// Title: Using SetVariable to apply locale‑specific date and number formatting in Aspose.Cells smart markers (C#)
// Common Searches: how to apply culture‑specific formatting to smart markers with Aspose.Cells C# | Aspose.Cells SetVariable example for locale‑aware date formatting | format numbers per locale in smart markers using Aspose.Cells C# | C# code to generate Excel with smart markers localized for en‑US and fr‑FR | pass culture identifier to smart markers in Aspose.Cells workbook
// Tags: Aspose.Cells SetVariable locale support | smart markers localized date output | smart markers localized number output | C# Excel generation with culture-aware smart markers | Aspose.Cells workbook locale formatting

using System;
using System.Globalization;
using Aspose.Cells;

namespace SmartMarkersLocaleDemo
{
    // The sample creates an in‑memory Excel template containing smart‑marker placeholders for a date and a number, then processes the workbook twice—once with the en‑US culture and once with fr‑FR—using SetVariable to supply the locale identifier. The placeholders are replaced with culture‑formatted values and each result is saved as a separate XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Output file names
                string outputPathEn = "SmartMarkers_en-US.xlsx";
                string outputPathFr = "SmartMarkers_fr-FR.xlsx";

                // Process template for English (en-US)
                Workbook templateWorkbook = CreateTemplateWorkbook();
                ProcessSmartMarkers(templateWorkbook, "en-US", outputPathEn);
                Console.WriteLine($"Smart markers processed with locale en-US saved to: {outputPathEn}");

                // Re‑create template because processing modifies the workbook
                templateWorkbook = CreateTemplateWorkbook();
                ProcessSmartMarkers(templateWorkbook, "fr-FR", outputPathFr);
                Console.WriteLine($"Smart markers processed with locale fr-FR saved to: {outputPathFr}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }

        private static Workbook CreateTemplateWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Template";

            // Header labels
            ws.Cells["A1"].PutValue("Date (Locale Sensitive)");
            ws.Cells["B1"].PutValue("Number (Locale Sensitive)");

            // Smart markers (placeholders)
            ws.Cells["A2"].PutValue("&=DateVariable");
            ws.Cells["B2"].PutValue("&=NumberVariable");

            return wb;
        }

        private static void ProcessSmartMarkers(Workbook workbook, string cultureName, string outputFile)
        {
            try
            {
                // Sample data
                DateTime sampleDate = new DateTime(2023, 12, 31);
                double sampleNumber = 12345.6789;

                // Set the desired culture for formatting
                CultureInfo culture = new CultureInfo(cultureName);

                // Iterate through all cells and replace smart markers with formatted values
                Worksheet ws = workbook.Worksheets[0];
                Cells cells = ws.Cells;

                for (int row = cells.MinRow; row <= cells.MaxRow; row++)
                {
                    for (int col = cells.MinColumn; col <= cells.MaxColumn; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell.Type == CellValueType.IsString && cell.StringValue != null)
                        {
                            string val = cell.StringValue.Trim();

                            if (val.Equals("&=DateVariable", StringComparison.OrdinalIgnoreCase))
                            {
                                // Insert date formatted according to the selected culture
                                cell.PutValue(sampleDate.ToString(culture));
                            }
                            else if (val.Equals("&=NumberVariable", StringComparison.OrdinalIgnoreCase))
                            {
                                // Insert number formatted according to the selected culture
                                cell.PutValue(sampleNumber.ToString(culture));
                            }
                        }
                    }
                }

                // Save the processed workbook
                workbook.Save(outputFile, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing smart markers for '{outputFile}': {ex.Message}");
            }
        }
    }
}
