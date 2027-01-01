// Title: Save an Excel workbook as an SXC (OpenDocument Spreadsheet) using Aspose.Cells OdsSaveOptions in C#
// Common Searches: C# code to export a Workbook to .sxc with Aspose.Cells | Using OdsSaveOptions to create OpenDocument Spreadsheet files in .NET | How to set ODF strict version when saving SXC with Aspose.Cells | Aspose.Cells example for saving workbook as SXC in C# | Convert Excel data to OpenDocument Spreadsheet (SXC) using Aspose.Cells
// Tags: Aspose.Cells export SXC with OdsSaveOptions | C# generate OpenDocument Spreadsheet file | set ODF strict version in Aspose.Cells | calculate formulas before saving workbook | OpenDocument Spreadsheet conversion .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Ods;

namespace SaveAsSxcWithOdsOptions
{
    // The example creates a new Workbook, fills cells with sample data, recalculates formulas, configures OdsSaveOptions, and saves the workbook as an SXC file (OpenDocument Spreadsheet) by calling Workbook.Save with a .sxc extension.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting SXC file will be saved
            string outputPath = "SampleOutput.sxc";

            try
            {
                // 1. Create a new workbook and obtain the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate some sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Oranges");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "SUM(B2:B3)";

                // 3. Recalculate formulas so that the total is stored
                workbook.CalculateFormula();

                // 4. Create OdsSaveOptions – this class is used for OpenDocument Spreadsheet formats.
                //    By saving to a file with the .sxc extension, Aspose.Cells will produce an SXC file.
                OdsSaveOptions odsOptions = new OdsSaveOptions();

                // Optional: set the ODF strict version if required (e.g., ODF 1.2)
                // odsOptions.OdfStrictVersion = OpenDocumentFormatVersionType.Odf12;

                // 5. Save the workbook as SXC using the OdsSaveOptions
                workbook.Save(outputPath, odsOptions);

                Console.WriteLine($"Workbook successfully saved as SXC at: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while saving the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
