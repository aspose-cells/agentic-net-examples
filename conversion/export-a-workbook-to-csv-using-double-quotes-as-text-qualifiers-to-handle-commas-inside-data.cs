// Title: Export an Aspose.Cells workbook to CSV with double‑quote text qualifiers in C#
// Common Searches: C# Aspose.Cells export Excel to CSV with double quotes around fields | how to set text qualifier for CSV export using Aspose.Cells in .NET | save workbook as CSV handling commas inside data with Aspose.Cells | Aspose.Cells TxtSaveOptions configure double‑quote quoting for CSV | C# generate CSV file with quoted values using Aspose.Cells
// Tags: Aspose.Cells TxtSaveOptions CSV export | CSV export with double‑quote qualifier Aspose.Cells | C# workbook to CSV text qualifier | handling commas in CSV using Aspose.Cells | SaveFormat.Csv QuoteType.Normal

using System;
using System.Text;
using Aspose.Cells;

// The example creates a workbook, adds rows that contain commas, configures TxtSaveOptions to use a comma separator and double‑quote text qualifiers, and saves the workbook as a CSV file named ExportedWithQuotes.csv.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and populate it with data that contains commas.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Header row
            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Description");

            // Data rows – note the commas inside the description text.
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue("Red, sweet fruit");

            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue("Yellow, long fruit");

            sheet.Cells["A4"].PutValue("Orange");
            sheet.Cells["B4"].PutValue("Citrus, juicy, vitamin C");

            // -----------------------------------------------------------------
            // 2. Configure TxtSaveOptions to use double quotes as the text qualifier.
            // -----------------------------------------------------------------
            TxtSaveOptions csvOptions = new TxtSaveOptions(SaveFormat.Csv)
            {
                // Use comma as the field separator.
                Separator = ',',
                SeparatorString = ",",
                // UTF‑8 encoding for broad character support.
                Encoding = Encoding.UTF8,
                // Quote values when needed (Aspose uses double quotes by default).
                QuoteType = TxtValueQuoteType.Normal
            };

            // -----------------------------------------------------------------
            // 3. Save the workbook as a CSV file using the configured options.
            // -----------------------------------------------------------------
            string outputFile = "ExportedWithQuotes.csv";
            workbook.Save(outputFile, csvOptions);

            Console.WriteLine($"Workbook successfully exported to CSV with double‑quote qualifiers: {outputFile}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during export:");
            Console.WriteLine(ex.Message);
        }
    }
}
