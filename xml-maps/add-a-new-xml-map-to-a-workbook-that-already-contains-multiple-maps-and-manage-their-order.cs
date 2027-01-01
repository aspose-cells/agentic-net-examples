using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Paths for files used in the demo
        string workbookPath = "input.xlsx";
        string outputPath = "output.xlsx";
        string firstXsdPath = "firstMap.xsd";
        string secondXsdPath = "secondMap.xsd";
        string newXsdPath = "newMap.xsd";

        try
        {
            // ------------------------------------------------------------
            // 1. Ensure sample XSD files exist (simple schemas for demo)
            // ------------------------------------------------------------
            CreateSimpleXsd(firstXsdPath, "FirstRoot");
            CreateSimpleXsd(secondXsdPath, "SecondRoot");
            CreateSimpleXsd(newXsdPath, "NewRoot");

            // ------------------------------------------------------------
            // 2. Prepare a workbook that already contains multiple XML maps
            // ------------------------------------------------------------
            Workbook workbook;
            if (File.Exists(workbookPath))
            {
                // Load existing workbook
                workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook \"{workbookPath}\".");
            }
            else
            {
                // Create a new workbook and add two XML maps
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook.");

                XmlMapCollection xmlMaps = workbook.Worksheets.XmlMaps;

                int idx1 = xmlMaps.Add(firstXsdPath);
                XmlMap map1 = xmlMaps[idx1];
                map1.Name = "FirstMap";

                int idx2 = xmlMaps.Add(secondXsdPath);
                XmlMap map2 = xmlMaps[idx2];
                map2.Name = "SecondMap";

                Console.WriteLine("Added initial XML maps:");
                PrintXmlMaps(xmlMaps);
            }

            // ------------------------------------------------------------
            // 3. Display current XML maps before adding the new one
            // ------------------------------------------------------------
            Console.WriteLine("\nCurrent XML maps before adding new map:");
            PrintXmlMaps(workbook.Worksheets.XmlMaps);

            // ------------------------------------------------------------
            // 4. Add a new XML map to the workbook
            // ------------------------------------------------------------
            XmlMapCollection collection = workbook.Worksheets.XmlMaps;
            int newMapIndex = collection.Add(newXsdPath);
            XmlMap newMap = collection[newMapIndex];
            newMap.Name = "NewMap";

            Console.WriteLine($"\nAdded new XML map \"{newMap.Name}\" at index {newMapIndex}.");

            // ------------------------------------------------------------
            // 5. Manage the order of XML maps
            //    Goal: Move the newly added map to the first position (index 0)
            // ------------------------------------------------------------
            try
            {
                // Preserve the paths of existing maps
                string[] existingPaths = new string[collection.Count];
                for (int i = 0; i < collection.Count; i++)
                {
                    existingPaths[i] = collection[i].RootElementName; // root element uniquely identifies the XSD used
                }

                // Clear the collection and re‑add maps in the desired order:
                // NewMap first, then the original maps.
                collection.Clear();

                // Re‑add NewMap first
                int idxNew = collection.Add(newXsdPath);
                collection[idxNew].Name = "NewMap";

                // Re‑add the original maps using their original XSD files
                collection.Add(firstXsdPath);
                collection[collection.Count - 1].Name = "FirstMap";

                collection.Add(secondXsdPath);
                collection[collection.Count - 1].Name = "SecondMap";

                Console.WriteLine("\nReordered XML maps: moved \"NewMap\" to index 0.");
            }
            catch (Exception reorderEx)
            {
                Console.WriteLine("Error while reordering XML maps:");
                Console.WriteLine(reorderEx.Message);
            }

            // ------------------------------------------------------------
            // 6. Verify the new order
            // ------------------------------------------------------------
            Console.WriteLine("\nXML maps after reordering:");
            PrintXmlMaps(collection);

            // ------------------------------------------------------------
            // 7. Save the workbook
            // ------------------------------------------------------------
            workbook.Save(outputPath);
            Console.WriteLine($"\nWorkbook saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
        finally
        {
            // Clean up temporary XSD files (optional)
            DeleteIfExists(firstXsdPath);
            DeleteIfExists(secondXsdPath);
            DeleteIfExists(newXsdPath);
        }
    }

    // Helper method to create a very simple XSD file with a single root element
    private static void CreateSimpleXsd(string path, string rootElementName)
    {
        if (File.Exists(path))
            return;

        string xsdContent = $@"<?xml version=""1.0"" encoding=""utf-8""?>
<xs:schema xmlns:xs=""http://www.w3.org/2001/XMLSchema"">
  <xs:element name=""{rootElementName}"">
    <xs:complexType>
      <xs:sequence>
        <xs:element name=""Item"" type=""xs:string"" minOccurs=""0"" maxOccurs=""unbounded""/>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

        File.WriteAllText(path, xsdContent);
        Console.WriteLine($"Created XSD file \"{path}\" with root element \"{rootElementName}\".");
    }

    // Helper method to print all XML maps in a collection
    private static void PrintXmlMaps(XmlMapCollection maps)
    {
        for (int i = 0; i < maps.Count; i++)
        {
            XmlMap map = maps[i];
            Console.WriteLine($"  Index {i}: Name = \"{map.Name}\", RootElement = \"{map.RootElementName}\"");
        }
    }

    // Helper method to delete a file if it exists
    private static void DeleteIfExists(string path)
    {
        try
        {
            if (File.Exists(path))
                File.Delete(path);
        }
        catch
        {
            // Ignored – cleanup is non‑critical
        }
    }
}