using System;
using System.IO;
using System.Xml.Linq;
using Aspose.Cells;

namespace WorksheetSummaryGenerator
{
    class Program
    {
        /// <summary>
        /// Generates an XML summary file containing information about each worksheet in an Excel workbook.
        /// The summary includes: worksheet name, TabId, MaxDataRow, MaxDataColumn, and shape count.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the input Excel file (required).
        /// args[1] - Path to the output XML summary file (required).
        /// </param>
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args == null || args.Length < 2)
            {
                Console.WriteLine("Usage: WorksheetSummaryGenerator <input_excel_path> <output_xml_path>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook (using a using‑statement to ensure proper disposal)
                using (Workbook workbook = new Workbook(inputPath))
                {
                    // Create the root XML element
                    XElement root = new XElement("Worksheets");

                    // Iterate through each worksheet in the workbook
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        // Retrieve required properties
                        string sheetName = sheet.Name;
                        int tabId = sheet.TabId;
                        int maxDataRow = sheet.Cells.MaxDataRow;       // Returns -1 if no data
                        int maxDataColumn = sheet.Cells.MaxDataColumn; // Returns -1 if no data
                        int shapeCount = sheet.Shapes.Count;

                        // Build XML element for the current worksheet
                        XElement sheetElement = new XElement("Worksheet",
                            new XElement("Name", sheetName),
                            new XElement("TabId", tabId),
                            new XElement("MaxDataRow", maxDataRow),
                            new XElement("MaxDataColumn", maxDataColumn),
                            new XElement("ShapeCount", shapeCount)
                        );

                        // Add to root
                        root.Add(sheetElement);
                    }

                    // Create the XDocument and save it
                    XDocument doc = new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
                    doc.Save(outputPath);

                    Console.WriteLine($"XML summary successfully written to: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors without swallowing them
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}