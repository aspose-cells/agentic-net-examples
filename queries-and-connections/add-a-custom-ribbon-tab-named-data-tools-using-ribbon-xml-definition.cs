// Title: Create a custom "Data Tools" ribbon tab in an XLSM workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add custom ribbon tab to macro-enabled workbook | how to set RibbonXml for XLSM file using Aspose.Cells | C# example for creating custom UI tab named Data Tools in Excel with Aspose.Cells | using Aspose.Cells to add import/export buttons to Excel ribbon | save workbook with custom ribbon XML using Aspose.Cells .NET
// Tags: custom ribbon tab Aspose.Cells .NET | RibbonXml assignment XLSM workbook | Excel macro-enabled custom UI XML | import export ribbon buttons C# Aspose.Cells | define Data Tools ribbon group

using System;
using Aspose.Cells;

namespace DataToolsRibbonDemo
{
    // The sample creates an XLSM workbook, adds sample data, defines Ribbon XML that introduces a "Data Tools" tab with Import and Export buttons, assigns the XML via the Workbook.RibbonXml property, saves the macro-enabled file, reloads it to verify the custom UI, and prints the applied XML and file path.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the workbook will be saved
            const string outputPath = "DataToolsWorkbook.xlsm";

            try
            {
                // 1. Create a new workbook (XLSM is required for Ribbon XML)
                Workbook workbook = new Workbook();

                // 2. (Optional) Add some sample data to illustrate the workbook content
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleData";
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Item A");
                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Item B");

                // 3. Define the Ribbon XML that adds a custom tab named "Data Tools"
                string ribbonXml =
                    "<customUI xmlns=\"http://schemas.microsoft.com/office/2006/01/customui\">" +
                    "  <ribbon>" +
                    "    <tabs>" +
                    "      <tab id=\"customTabDataTools\" label=\"Data Tools\">" +
                    "        <group id=\"customGroupDataTools\" label=\"Data Operations\">" +
                    "          <button id=\"btnImport\" label=\"Import Data\" size=\"large\" onAction=\"OnImportData\"/>" +
                    "          <button id=\"btnExport\" label=\"Export Data\" size=\"large\" onAction=\"OnExportData\"/>" +
                    "        </group>" +
                    "      </tab>" +
                    "    </tabs>" +
                    "  </ribbon>" +
                    "</customUI>";

                // 4. Assign the Ribbon XML to the workbook
                workbook.RibbonXml = ribbonXml;

                // 5. Save the workbook. Use the XLSM format because Ribbon customizations are stored in macro-enabled files.
                workbook.Save(outputPath, SaveFormat.Xlsm);

                // 6. Verify that the RibbonXml property was set correctly (read‑back)
                Workbook loadedWorkbook = new Workbook(outputPath);
                Console.WriteLine("Ribbon XML successfully applied:");
                Console.WriteLine(loadedWorkbook.RibbonXml);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no failures are hidden.
                Console.Error.WriteLine("An error occurred while creating the workbook with a custom ribbon:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
