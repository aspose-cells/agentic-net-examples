// Title: Export a Workbook to Flat ODS (FODS) using Aspose.Cells OdsSaveOptions in C#
// Common Searches: C# Aspose.Cells export workbook to flat ODS file | How to use OdsSaveOptions to create a .fods file in .NET | Saving Excel workbook as Flat ODS with Aspose.Cells API | Set ODF strict version when generating FODS with Aspose.Cells | Convert Excel data to Flat ODS format using Aspose.Cells C#
// Tags: Aspose.Cells OdsSaveOptions export | Flat ODS generation C# | Workbook save as FODS .NET | ODF 1.2 strict version setting Aspose | Excel to Flat ODS conversion Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Ods;

namespace SaveAsFodsDemo
{
    // The example creates a Workbook, populates it with sample data and a formula, calculates the formula, configures OdsSaveOptions (including ODF 1.2 strict version), and saves the workbook as a Flat ODS (.fods) file using Aspose.Cells for .NET, with error handling.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and populate it with sample data.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Oranges");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas so the total is stored.
                workbook.CalculateFormula();

                // 2. Configure OdsSaveOptions for Flat ODS (FODS) output.
                OdsSaveOptions saveOptions = new OdsSaveOptions
                {
                    // Optional: set the ODF strict version (e.g., ODF 1.2)
                    OdfStrictVersion = OpenDocumentFormatVersionType.Odf12
                };

                // 3. Save the workbook as a Flat ODS file.
                string outputPath = "SampleOutput.fods";
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook successfully saved as Flat ODS to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Log any errors that occur during processing.
                Console.WriteLine("An error occurred while saving the workbook as FODS:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
