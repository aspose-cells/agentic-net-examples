using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsXmlMapXlsbSave
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input_with_xmlmap.xlsx";
            string outputPath = "output_with_xmlmap.xlsb";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook that already contains an XML map
                Workbook workbook = new Workbook(inputPath);

                // Ensure that at least one XML map is attached
                if (workbook.Worksheets.XmlMaps.Count == 0)
                {
                    Console.WriteLine("Warning: No XML maps found in the workbook. The saved XLSB will not contain any XML map.");
                }
                else
                {
                    // Display information about the first XML map
                    XmlMap firstMap = workbook.Worksheets.XmlMaps[0];
                    Console.WriteLine($"XML Map found: Name = '{firstMap.Name}', RootElement = '{firstMap.RootElementName}'");
                }

                // Perform some modifications to demonstrate that the workbook is changed
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Example modification: add a timestamp in cell A1
                cells["A1"].PutValue($"Modified on {DateTime.Now:G}");

                // Example modification: add a new row of sample data
                int lastRow = cells.MaxDataRow + 1;
                cells[lastRow, 0].PutValue("SampleItem");
                cells[lastRow, 1].PutValue(12345);

                // Recalculate formulas if any
                workbook.CalculateFormula();

                // Prepare XlsbSaveOptions to retain XML maps (default behavior retains them)
                XlsbSaveOptions saveOptions = new XlsbSaveOptions
                {
                    // Optional: set compression type or other options as needed
                    CompressionType = OoxmlCompressionType.Level6,
                    ExportAllColumnIndexes = true,
                    ClearData = false,
                    CreateDirectory = true
                };

                // Save the workbook as XLSB
                workbook.Save(outputPath, saveOptions);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}' with XML map retained.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}