using System;
using System.Collections;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Expect the first argument to be the path of the workbook to analyze.
        if (args.Length < 1)
        {
            Console.WriteLine("Usage: Program.exe <workbook.xlsx>");
            return;
        }

        string workbookPath = args[0];

        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"Error: File not found – {workbookPath}");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(workbookPath);

            // Access the collection of XML maps defined for the workbook.
            XmlMapCollection xmlMaps = workbook.Worksheets.XmlMaps;

            if (xmlMaps.Count == 0)
            {
                Console.WriteLine("No XML maps are defined in the workbook.");
                return;
            }

            // Header for the summary report.
            Console.WriteLine("XML Map Summary Report");
            Console.WriteLine("Map Name\tRoot Element\tLinked Cells Count");

            // Iterate through each XML map.
            foreach (XmlMap xmlMap in xmlMaps)
            {
                string mapName = xmlMap.Name ?? "(unnamed)";
                string rootElement = xmlMap.RootElementName ?? "(none)";

                // Count cells that are linked to this map.
                int linkedCellCount = 0;

                // The obsolete XmlMapQuery method can be used to retrieve the cell areas
                // that are bound to a specific XML path. We'll query the root element path.
                // Path format for a simple root element is "/RootElementName".
                string queryPath = "/" + rootElement;

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // XmlMapQuery returns an ArrayList of CellArea objects.
                    ArrayList areas = sheet.XmlMapQuery(queryPath, xmlMap);

                    foreach (object obj in areas)
                    {
                        if (obj is CellArea area)
                        {
                            int rows = area.EndRow - area.StartRow + 1;
                            int cols = area.EndColumn - area.StartColumn + 1;
                            linkedCellCount += rows * cols;
                        }
                    }
                }

                Console.WriteLine($"{mapName}\t{rootElement}\t{linkedCellCount}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
        }
    }
}