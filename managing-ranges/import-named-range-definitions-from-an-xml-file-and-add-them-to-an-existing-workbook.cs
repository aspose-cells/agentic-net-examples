using System;
using System.IO;
using System.Xml.Linq;
using Aspose.Cells;

namespace ImportNamedRanges
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected arguments:
        ///   1. Path to the existing workbook (e.g., input.xlsx)
        ///   2. Path to the XML file containing named range definitions (e.g., ranges.xml)
        ///   3. (Optional) Path for the output workbook. If omitted, the input workbook will be overwritten.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ImportNamedRanges <workbookPath> <namedRangesXmlPath> [outputWorkbookPath]");
                return;
            }

            string workbookPath = args[0];
            string xmlPath = args[1];
            string outputPath = args.Length >= 3 ? args[2] : workbookPath;

            // Verify that the workbook file exists
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            // Verify that the XML file exists
            if (!File.Exists(xmlPath))
            {
                Console.WriteLine($"Error: XML file not found at '{xmlPath}'.");
                return;
            }

            try
            {
                // Load the existing workbook
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook '{workbookPath}'. Worksheets count: {workbook.Worksheets.Count}");

                // Load and parse the XML file
                XDocument doc = XDocument.Load(xmlPath);
                // Expected XML format:
                // <NamedRanges>
                //   <NamedRange Name="MyRange" RefersTo="Sheet1!$A$1:$B$2" />
                //   ...
                // </NamedRanges>

                if (doc.Root == null)
                {
                    Console.WriteLine("Error: XML file does not contain a root element.");
                    return;
                }

                var namedRangeElements = doc.Root.Elements("NamedRange");
                int addedCount = 0;

                foreach (var elem in namedRangeElements)
                {
                    try
                    {
                        XAttribute nameAttr = elem.Attribute("Name");
                        XAttribute refersToAttr = elem.Attribute("RefersTo");

                        if (nameAttr == null || refersToAttr == null)
                        {
                            Console.WriteLine("Warning: Skipping a <NamedRange> element missing required attributes.");
                            continue;
                        }

                        string rangeName = nameAttr.Value.Trim();
                        string refersTo = refersToAttr.Value.Trim();

                        if (string.IsNullOrEmpty(rangeName) || string.IsNullOrEmpty(refersTo))
                        {
                            Console.WriteLine("Warning: Empty Name or RefersTo for a named range. Skipping.");
                            continue;
                        }

                        // Add the named range to the workbook's name collection
                        NameCollection names = workbook.Worksheets.Names;
                        int index = names.Add(rangeName);               // Add name entry
                        Name nameObj = names[index];
                        nameObj.RefersTo = refersTo;                    // Set the reference

                        Console.WriteLine($"Added named range: Name='{rangeName}', RefersTo='{refersTo}'");
                        addedCount++;
                    }
                    catch (Exception innerEx)
                    {
                        Console.WriteLine($"Warning: Failed to add a named range. Details: {innerEx.Message}");
                    }
                }

                // Save the workbook (overwrite or new file)
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Successfully saved workbook with {addedCount} named range(s) to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}