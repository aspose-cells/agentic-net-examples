using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Ods;

namespace ExportWorkbookToOdsWithXmlMap
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPath = "output.ods";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' not found.");
                return;
            }

            try
            {
                // Load the workbook (it may contain one or more XML maps)
                Workbook workbook = new Workbook(inputPath);

                // Display XML map information, if any
                int xmlMapCount = workbook.Worksheets.XmlMaps.Count;
                Console.WriteLine($"Workbook loaded. XML map count: {xmlMapCount}");
                for (int i = 0; i < xmlMapCount; i++)
                {
                    XmlMap map = workbook.Worksheets.XmlMaps[i];
                    Console.WriteLine($"  Map {i + 1}: Name = '{map.Name}', RootElement = '{map.RootElementName}'");
                }

                // Prepare ODS save options – default options retain XML map definitions
                OdsSaveOptions odsOptions = new OdsSaveOptions();

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as ODS. The XML maps are retained in the ODS package.
                workbook.Save(outputPath, odsOptions);

                Console.WriteLine($"Workbook successfully exported to ODS file: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during export: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}