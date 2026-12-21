// Title: How to export an Aspose.Cells workbook to ODS with ODF 1.3 compliance using OdsSaveOptions in C#
// Common Searches: Aspose.Cells C# export workbook to ODS with ODF 1.3 compliance | set OdfStrictVersion to Odf13 using OdsSaveOptions in .NET | save Excel file as ODS 1.3 format with Aspose.Cells API | configure OdsSaveOptions for ODF 1.3 in C# example | convert workbook to ODS 1.3 using Aspose.Cells and calculate formulas
// Tags: OdsSaveOptions OdfStrictVersion Odf13 | Aspose.Cells ODS 1.3 export | C# ODF 1.3 compliance | Workbook to ODS conversion C# | OpenDocumentFormatVersionType Odf13

using System;
using Aspose.Cells;
using Aspose.Cells.Ods;

namespace OdsVersion13Demo
{
    // The example creates a Workbook, fills it with sample data, evaluates formulas, sets OdsSaveOptions.OdfStrictVersion to Odf13 for ODF 1.3 compliance, and saves the file as an ODS document using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Oranges");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas so that the total is stored
                workbook.CalculateFormula();

                // Configure ODS save options for ODF 1.3 compliance
                OdsSaveOptions odsOptions = new OdsSaveOptions
                {
                    // Set the strict ODF version to 1.3
                    OdfStrictVersion = OpenDocumentFormatVersionType.Odf13
                };

                // Define output path
                string outputPath = "output_v13.ods";

                // Save the workbook as ODS using the configured options
                workbook.Save(outputPath, odsOptions);

                Console.WriteLine($"Workbook successfully saved as ODS with ODF 1.3 compliance at: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the ODS file:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
