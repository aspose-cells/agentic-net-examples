using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths (can be supplied via command‑line arguments)
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

        // Verify that the input workbook exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook that potentially contains XML maps
            Workbook workbook = new Workbook(inputPath);
            XmlMapCollection xmlMaps = workbook.Worksheets.XmlMaps;

            if (xmlMaps.Count == 0)
            {
                Console.WriteLine("No XmlMap objects found in the workbook. Nothing to remove.");
            }
            else
            {
                // Iterate over a copy of the collection because we will modify it
                for (int i = xmlMaps.Count - 1; i >= 0; i--)
                {
                    XmlMap map = xmlMaps[i];
                    Console.WriteLine($"Processing XmlMap \"{map.Name}\" (Root element: {map.RootElementName})");

                    // Clear all cells that are linked to this XmlMap.
                    // We query each worksheet for areas that are bound to any path of the map.
                    // Using the root element name as the query path retrieves the top‑level bindings.
                    string queryPath = "/" + map.RootElementName;

                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        CellArea[] areas = sheet.GetAreasOfXmlMapQuery(queryPath, map);
                        if (areas != null && areas.Length > 0)
                        {
                            foreach (CellArea area in areas)
                            {
                                for (int row = area.StartRow; row <= area.EndRow; row++)
                                {
                                    for (int col = area.StartColumn; col <= area.EndColumn; col++)
                                    {
                                        // Clear value, formula and style (if needed)
                                        Cell cell = sheet.Cells[row, col];
                                        cell.PutValue(string.Empty);
                                        cell.Formula = string.Empty;
                                    }
                                }
                            }
                        }
                    }

                    // After clearing linked cells, remove the map from the collection
                    xmlMaps.RemoveAt(i);
                    Console.WriteLine($"Removed XmlMap \"{map.Name}\".");
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}