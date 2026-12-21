// Title: How to save an Aspose.Cells workbook as ODS (ODF 1.2) using OdsSaveOptions in C#
// Common Searches: C# Aspose.Cells export Excel to ODS with ODF 1.2 compliance | Set OdfStrictVersion to Odf12 when saving workbook as ODS using Aspose.Cells | Aspose.Cells OdsSaveOptions example for ODF 1.2 in .NET | Save workbook as OpenDocument Spreadsheet (ODS) with strict ODF 1.2 using Aspose.Cells | How to enforce ODF 1.2 when converting Excel to ODS in C#
// Tags: Aspose.Cells OdsSaveOptions ODF12 compliance | C# export to OpenDocument Spreadsheet format | set OdfStrictVersion Odf12 Aspose.Cells | save workbook as ODS .NET | Excel to ODS conversion with strict ODF version

using System;
using Aspose.Cells;
using Aspose.Cells.Ods;

namespace SaveAsOdsOdf12
{
    // The example creates a Workbook, fills it with sample data, calculates formulas, configures OdsSaveOptions with OdfStrictVersion set to Odf12, and saves the file as an ODS document that conforms to ODF 1.2.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Oranges");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "SUM(B2:B3)";

                // Calculate formulas so that the total is stored
                workbook.CalculateFormula();

                // Configure ODS save options to enforce ODF 1.2 compliance
                OdsSaveOptions odsOptions = new OdsSaveOptions
                {
                    // The enum OpenDocumentFormatVersionType.Odf12 corresponds to ODF 1.2
                    OdfStrictVersion = OpenDocumentFormatVersionType.Odf12
                };

                // Define output file path
                string outputPath = "SampleOdf12.ods";

                // Save the workbook as ODS with the specified options
                workbook.Save(outputPath, odsOptions);

                Console.WriteLine($"Workbook successfully saved as ODS (ODF 1.2) to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while saving the workbook as ODS:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
