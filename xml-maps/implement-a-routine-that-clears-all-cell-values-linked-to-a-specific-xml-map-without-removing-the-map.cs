using System;
using System.Collections;
using Aspose.Cells;

namespace ClearXmlMapValues
{
    class Program
    {
        /// <summary>
        /// Clears all cell values that are linked to a specific XML map while keeping the map itself intact.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the source Excel file (e.g., "input.xlsx")
        /// args[1] - Name of the XML map to clear (e.g., "MyMap")
        /// args[2] - Path for the resulting workbook (e.g., "output.xlsx")
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: ClearXmlMapValues <input.xlsx> <XmlMapName> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string xmlMapName = args[1];
            string outputPath = args[2];

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Locate the requested XmlMap in the workbook's XmlMaps collection
                XmlMap targetMap = null;
                foreach (XmlMap map in workbook.Worksheets.XmlMaps)
                {
                    if (string.Equals(map.Name, xmlMapName, StringComparison.OrdinalIgnoreCase))
                    {
                        targetMap = map;
                        break;
                    }
                }

                if (targetMap == null)
                {
                    Console.WriteLine($"XmlMap named \"{xmlMapName}\" was not found in the workbook.");
                    return;
                }

                Console.WriteLine($"Found XmlMap \"{targetMap.Name}\". Beginning to clear linked cells...");

                // Iterate through each worksheet and clear cells that are bound to the map.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // The XmlMapQuery method returns an ArrayList of CellArea objects that represent
                    // ranges linked to the supplied XPath. Using \"//*\" selects all nodes under the root,
                    // effectively returning every cell bound to the map in the worksheet.
                    ArrayList linkedAreas = sheet.XmlMapQuery("//*", targetMap);

                    if (linkedAreas == null || linkedAreas.Count == 0)
                        continue; // No linked cells on this sheet.

                    foreach (CellArea area in linkedAreas)
                    {
                        // Clear each cell in the area.
                        for (int row = area.StartRow; row <= area.EndRow; row++)
                        {
                            for (int col = area.StartColumn; col <= area.EndColumn; col++)
                            {
                                // Setting an empty string removes the value but keeps the cell format and the XML binding.
                                sheet.Cells[row, col].PutValue(string.Empty);
                            }
                        }
                    }
                }

                // Save the workbook – the XmlMap itself remains unchanged.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"All linked cell values cleared. Result saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}