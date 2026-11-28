// Title: How to export an Aspose.Cells workbook to CSV using double quotes as text qualifiers in C#
// Common Searches: Aspose.Cells C# export workbook to CSV with double quotes to preserve commas | Configure TxtSaveOptions in .NET for CSV export with double‑quote qualifiers | C# generate CSV from Excel where fields containing commas are automatically quoted | Set separator and quote type for CSV output using Aspose.Cells API | Save workbook as UTF‑8 CSV with quoted fields using Aspose.Cells in C#
// Tags: Aspose.Cells CSV export double‑quote qualifier | TxtSaveOptions CSV separator and quote configuration | Preserve commas in CSV using Aspose.Cells | C# workbook to CSV with text qualifiers | UTF‑8 encoded CSV output Aspose.Cells

using System;
using System.Text;
using Aspose.Cells;

namespace ExportWorkbookToCsv
{
    // The example creates a workbook, fills cells with values that contain commas and embedded quotes, configures TxtSaveOptions to use a comma separator, normal double‑quote quoting, and UTF‑8 encoding, and then saves the workbook as a CSV file where the double‑quote text qualifier ensures commas inside data are correctly preserved.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate cells with data that contains commas.
                //    The double quotes will be used as text qualifiers when the
                //    CSV is generated, so commas inside the text are preserved.
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Description");

                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue("Fresh, red, sweet");

                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue("Yellow, soft, \"ripe\"");

                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue("Small, \"dark red\", tart");

                // -----------------------------------------------------------------
                // 3. Configure TxtSaveOptions to export as CSV with double‑quote
                //    text qualifiers. The default qualifier is the double quote
                //    character (\"), but we set the options explicitly for clarity.
                // -----------------------------------------------------------------
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    // Use comma as the field separator.
                    Separator = ',',
                    SeparatorString = ",",

                    // Ensure that values are quoted only when necessary.
                    // The normal quote type uses double quotes as the qualifier.
                    QuoteType = TxtValueQuoteType.Normal,

                    // Encoding can be set to UTF‑8 to support all characters.
                    Encoding = Encoding.UTF8,

                    // Optional: keep the first row as header (not required for CSV,
                    // but shown here as an example of additional settings).
                    TrimLeadingBlankRowAndColumn = true
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as a CSV file using the configured options.
                // -----------------------------------------------------------------
                string outputPath = "ExportedData.csv";
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook successfully exported to CSV at: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the workbook to CSV:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
