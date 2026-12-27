using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Paths for the input and output workbooks.
        string inputPath = "InputWithXmlMaps.xlsx";
        string outputPath = "OutputAfterRemovingXmlMap.xlsx";

        Workbook workbook;

        // Load an existing workbook if it exists; otherwise create a new one.
        if (File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from '{inputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }
        }
        else
        {
            workbook = new Workbook();
            Console.WriteLine("Created a new workbook (no input file found).");
        }

        // Access the collection of XML maps.
        XmlMapCollection xmlMaps = workbook.Worksheets.XmlMaps;

        // Ensure there is at least one XML map so we can demonstrate removal.
        if (xmlMaps.Count == 0)
        {
            // Add a dummy XML map using a simple XSD schema string.
            string xmlSchema = @"<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
                                    <xs:element name='Root'>
                                        <xs:complexType>
                                            <xs:sequence>
                                                <xs:element name='Item' maxOccurs='unbounded'>
                                                    <xs:complexType>
                                                        <xs:sequence>
                                                            <xs:element name='Name' type='xs:string'/>
                                                            <xs:element name='Value' type='xs:int'/>
                                                        </xs:sequence>
                                                    </xs:complexType>
                                                </xs:element>
                                            </xs:sequence>
                                        </xs:complexType>
                                    </xs:element>
                                </xs:schema>";

            try
            {
                int addedIndex = xmlMaps.Add(xmlSchema);
                Console.WriteLine($"Added dummy XML map at index {addedIndex} with name '{xmlMaps[addedIndex].Name}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to add XML map: {ex.Message}");
                return;
            }
        }

        Console.WriteLine($"XML map count before removal: {xmlMaps.Count}");

        // Choose the index of the XML map to remove.
        // For this demo we remove the first map (index 0).
        int indexToRemove = 0;

        if (indexToRemove < 0 || indexToRemove >= xmlMaps.Count)
        {
            Console.WriteLine($"Invalid removal index {indexToRemove}. No map will be removed.");
        }
        else
        {
            try
            {
                // Remove the XML map at the specified index.
                xmlMaps.RemoveAt(indexToRemove);
                Console.WriteLine($"Successfully removed XML map at index {indexToRemove}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while removing XML map: {ex.Message}");
                return;
            }
        }

        Console.WriteLine($"XML map count after removal: {xmlMaps.Count}");

        // Save the modified workbook.
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}