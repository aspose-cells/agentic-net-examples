using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace XmlMapComparer
{
    class Program
    {
        /// <summary>
        /// Entry point. Compares two XML maps in the same workbook, finds overlapping cell assignments,
        /// and resolves conflicts by clearing the overlapping cells of the second map.
        /// </summary>
        static void Main(string[] args)
        {
            // Path to the workbook that contains at least two XML maps.
            const string inputPath = "input.xlsx";
            const string outputPath = "output_resolved.xlsx";

            // The worksheet that holds the XML mapped data (usually the first sheet).
            const string sheetName = "Sheet1";

            // Example XML element paths that are mapped in the workbook.
            // In a real scenario you would extract these from the XML schema or know them beforehand.
            string[] xmlElementPaths = new string[]
            {
                "/Root/Item/Name",
                "/Root/Item/Value"
            };

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[sheetName];

                // Ensure there are at least two XML maps.
                if (workbook.Worksheets.XmlMaps.Count < 2)
                {
                    Console.WriteLine("The workbook must contain at least two XML maps.");
                    return;
                }

                // Get the first two XML maps.
                XmlMap map1 = workbook.Worksheets.XmlMaps[0];
                XmlMap map2 = workbook.Worksheets.XmlMaps[1];

                Console.WriteLine($"Map1: {map1.Name}");
                Console.WriteLine($"Map2: {map2.Name}");

                // Build sets of cell addresses for each map.
                HashSet<string> map1Cells = GetMappedCellAddresses(worksheet, map1, xmlElementPaths);
                HashSet<string> map2Cells = GetMappedCellAddresses(worksheet, map2, xmlElementPaths);

                // Find overlapping cells.
                HashSet<string> overlapping = new HashSet<string>(map1Cells);
                overlapping.IntersectWith(map2Cells);

                if (overlapping.Count == 0)
                {
                    Console.WriteLine("No overlapping cell assignments were found between the two XML maps.");
                }
                else
                {
                    Console.WriteLine("Overlapping cells detected:");
                    foreach (string addr in overlapping)
                    {
                        Console.WriteLine($" - {addr}");
                    }

                    // Resolve conflict: clear the overlapping cells belonging to the second map.
                    foreach (string addr in overlapping)
                    {
                        Cell cell = worksheet.Cells[addr];
                        cell.PutValue(string.Empty); // or any other conflict‑resolution logic
                    }

                    Console.WriteLine("Conflicts resolved by clearing overlapping cells of the second map.");
                }

                // Save the workbook with resolved conflicts.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        /// <summary>
        /// Retrieves all cell addresses that are linked to the supplied XML map for the given element paths.
        /// </summary>
        /// <param name="worksheet">Worksheet containing the mapped data.</param>
        /// <param name="xmlMap">The XML map to query.</param>
        /// <param name="paths">Array of XML element paths to query.</param>
        /// <returns>A set of cell addresses (e.g., "A1", "B2") mapped by the XML map.</returns>
        private static HashSet<string> GetMappedCellAddresses(Worksheet worksheet, XmlMap xmlMap, string[] paths)
        {
            HashSet<string> addresses = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (string path in paths)
            {
                // Get all cell areas that are mapped to the current XML element path.
                CellArea[] areas = worksheet.GetAreasOfXmlMapQuery(path, xmlMap);

                foreach (CellArea area in areas)
                {
                    // Iterate through every cell inside the area.
                    for (int row = area.StartRow; row <= area.EndRow; row++)
                    {
                        for (int col = area.StartColumn; col <= area.EndColumn; col++)
                        {
                            string addr = CellsHelper.CellIndexToName(row, col);
                            addresses.Add(addr);
                        }
                    }
                }
            }

            return addresses;
        }
    }
}