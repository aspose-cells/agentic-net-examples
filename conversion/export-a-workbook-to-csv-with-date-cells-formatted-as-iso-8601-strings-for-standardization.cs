// Title: Export Aspose.Cells workbook to CSV with ISO‑8601 date strings using C#
// Common Searches: Aspose.Cells C# export worksheet to CSV preserving custom date format | C# save Excel workbook as CSV with dates in ISO 8601 format | Apply ISO 8601 style to a column before CSV export using Aspose.Cells | Use TxtSaveOptions DisplayStyle to write formatted dates to CSV in C# | Export only the active sheet to CSV with comma delimiter using Aspose.Cells
// Tags: CSV export with ISO 8601 date strings Aspose.Cells | Custom date style application to column B Aspose.Cells | TxtSaveOptions format strategy DisplayStyle C# | Active sheet CSV export Aspose.Cells | Set CSV separator comma Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorkbookToCsvIsoDate
{
    // The example creates a workbook, adds ID, DateTime, and description rows, defines a custom style using the ISO 8601 pattern "yyyy-MM-ddTHH:mm:ss", and applies it to all DateTime cells in column B. TxtSaveOptions are configured for CSV output with a comma separator, exporting only the active sheet, and using the DisplayStyle strategy so the formatted dates are written. The workbook is saved as "output_iso_dates.csv" and the file path and content are displayed.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook (or load an existing one)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate some data including date values
                // -----------------------------------------------------------------
                // Header row
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("EventDate");
                cells["C1"].PutValue("Description");

                // Sample rows
                cells["A2"].PutValue(1);
                cells["B2"].PutValue(new DateTime(2023, 5, 17, 14, 30, 0)); // 2023-05-17T14:30:00
                cells["C2"].PutValue("Launch");

                cells["A3"].PutValue(2);
                cells["B3"].PutValue(DateTime.UtcNow); // current UTC time
                cells["C3"].PutValue("Update");

                // -----------------------------------------------------------------
                // 3. Apply ISO 8601 date format to the date column (B)
                // -----------------------------------------------------------------
                Style isoDateStyle = workbook.CreateStyle();
                // ISO 8601 format: yyyy-MM-ddTHH:mm:ss
                isoDateStyle.Custom = "yyyy-MM-ddTHH:mm:ss";

                // Apply the style to the entire column B (from row 2 onward)
                for (int row = 1; row <= sheet.Cells.MaxDataRow; row++)
                {
                    Cell cell = cells[row, 1]; // Column B (zero‑based index 1)
                    if (cell.Type == CellValueType.IsDateTime)
                    {
                        cell.SetStyle(isoDateStyle);
                    }
                }

                // -----------------------------------------------------------------
                // 4. Configure CSV (text) save options
                // -----------------------------------------------------------------
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    Separator = ',',               // Use comma as delimiter
                    ExportAllSheets = false,       // Export only the active sheet
                    // Ensure the displayed value (with the custom format) is used
                    FormatStrategy = CellValueFormatStrategy.DisplayStyle
                };

                // -----------------------------------------------------------------
                // 5. Save the workbook as CSV
                // -----------------------------------------------------------------
                string outputPath = "output_iso_dates.csv";
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook successfully exported to CSV with ISO 8601 dates: {Path.GetFullPath(outputPath)}");
                Console.WriteLine("CSV content preview:");
                Console.WriteLine(File.ReadAllText(outputPath));
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
