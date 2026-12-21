// Title: Export an Aspose.Cells workbook to CSV with ISO‑8601 date formatting in C#
// Common Searches: C# Aspose.Cells export worksheet to CSV with ISO 8601 date format | How to preserve custom date format when saving CSV using Aspose.Cells | Aspose.Cells TxtSaveOptions DisplayStyle for ISO 8601 dates in CSV | Export only active sheet to CSV with UTF‑8 encoding using Aspose.Cells | Set custom date style yyyy-MM-ddTHH:mm:ss for CSV output in C#
// Tags: Aspose.Cells CSV export with custom date format | ISO 8601 date strings in CSV using TxtSaveOptions | C# DisplayStyle format strategy for CSV output | Export single worksheet to CSV Aspose.Cells | UTF-8 encoded CSV export Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace ExportWorkbookToCsvIsoDate
{
    // The example creates a workbook, adds ID, Name, and CreatedDate columns, applies an ISO‑8601 custom format (yyyy‑MM‑ddTHH:mm:ss) to the date cells, configures TxtSaveOptions (comma separator, UTF‑8, ExportAllSheets = false, FormatStrategy = DisplayStyle) and saves the active sheet as a CSV file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path for the output CSV file
                string outputCsvPath = "ExportedDataIso8601.csv";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate some sample data including date values
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["C1"].PutValue("CreatedDate");

                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["C2"].PutValue(DateTime.Now);

                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Bob");
                sheet.Cells["C3"].PutValue(new DateTime(2023, 5, 15, 14, 30, 0));

                // Apply ISO 8601 format to all date cells (column C)
                string iso8601Format = "yyyy-MM-ddTHH:mm:ss";
                for (int row = 2; row <= 3; row++)
                {
                    Cell dateCell = sheet.Cells[row, 2]; // Column C (zero‑based index 2)
                    Style style = dateCell.GetStyle();
                    style.Custom = iso8601Format;
                    dateCell.SetStyle(style);
                }

                // Configure TxtSaveOptions for CSV export
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    Separator = ',',                     // Use comma as delimiter
                    Encoding = Encoding.UTF8,            // UTF‑8 encoding
                    ExportAllSheets = false,             // Export only the active sheet
                    FormatStrategy = CellValueFormatStrategy.DisplayStyle // Respect cell's display format
                };

                // Save the workbook as CSV
                workbook.Save(outputCsvPath, saveOptions);

                Console.WriteLine($"Workbook successfully exported to CSV at: {Path.GetFullPath(outputCsvPath)}");
                Console.WriteLine("Sample of exported content:");
                Console.WriteLine(File.ReadAllText(outputCsvPath));
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during export:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
