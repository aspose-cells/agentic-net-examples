using System;
using System.Collections.Generic;
using System.IO;
using System.Xml;
using System.Xml.Schema;
using Aspose.Cells;

namespace XmlMapValidationDemo
{
    class Program
    {
        // List to hold validation error messages
        private static readonly List<string> ValidationErrors = new List<string>();

        static void Main(string[] args)
        {
            // Expect two arguments: path to XSD schema and path to XML file
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: XmlMapValidationDemo <schema.xsd> <data.xml>");
                return;
            }

            string xsdPath = args[0];
            string xmlPath = args[1];

            if (!File.Exists(xsdPath))
            {
                Console.WriteLine($"XSD schema file not found: {xsdPath}");
                return;
            }

            if (!File.Exists(xmlPath))
            {
                Console.WriteLine($"XML data file not found: {xmlPath}");
                return;
            }

            // Step 1: Load the XSD schema into an XmlSchemaSet
            XmlSchemaSet schemaSet = new XmlSchemaSet();
            try
            {
                using (FileStream xsdStream = File.OpenRead(xsdPath))
                {
                    XmlSchema schema = XmlSchema.Read(xsdStream, ValidationEventHandler);
                    if (schema != null)
                    {
                        schemaSet.Add(schema);
                    }
                }

                schemaSet.CompilationSettings = new XmlSchemaCompilationSettings { EnableUpaCheck = true };
                schemaSet.Compile();
                Console.WriteLine("XSD schema loaded and compiled successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load/compile XSD schema: {ex.Message}");
                return;
            }

            // Step 2: Validate the XML file against the loaded schema
            XmlReaderSettings settings = new XmlReaderSettings
            {
                ValidationType = System.Xml.ValidationType.Schema, // Resolve ambiguity
                Schemas = schemaSet,
                ValidationFlags =
                    XmlSchemaValidationFlags.ProcessIdentityConstraints |
                    XmlSchemaValidationFlags.ReportValidationWarnings |
                    XmlSchemaValidationFlags.ProcessInlineSchema |
                    XmlSchemaValidationFlags.ProcessSchemaLocation
            };
            settings.ValidationEventHandler += ValidationEventHandler;

            try
            {
                using (XmlReader reader = XmlReader.Create(xmlPath, settings))
                {
                    while (reader.Read()) { /* reading triggers validation */ }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception during XML validation: {ex.Message}");
                return;
            }

            // Step 3: Report validation results
            if (ValidationErrors.Count == 0)
            {
                Console.WriteLine("XML validation succeeded. No errors found.");
            }
            else
            {
                Console.WriteLine("XML validation failed with the following errors:");
                foreach (string err in ValidationErrors)
                {
                    Console.WriteLine($"- {err}");
                }
                // Since validation failed, we stop further processing
                return;
            }

            // Step 4: Demonstrate creating an XML map in Aspose.Cells using the same XSD
            try
            {
                Workbook workbook = new Workbook();

                // Add the XML map (the XSD) to the workbook's XmlMaps collection
                int mapIndex = workbook.Worksheets.XmlMaps.Add(xsdPath);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                Console.WriteLine($"XML map added to workbook. Map name: {xmlMap.Name}, Root element: {xmlMap.RootElementName}");

                // Import the validated XML data into the workbook using the map
                workbook.ImportXml(xmlPath, "Sheet1", 0, 0);
                Console.WriteLine("XML data imported into workbook successfully.");

                // Save the workbook to demonstrate that everything worked
                string outputDir = Path.GetDirectoryName(xmlPath) ?? Environment.CurrentDirectory;
                string outputPath = Path.Combine(outputDir, "ValidatedOutput.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while working with Aspose.Cells: {ex.Message}");
            }
        }

        // Validation event handler used by both XSD loading and XML validation
        private static void ValidationEventHandler(object sender, ValidationEventArgs e)
        {
            string message = $"Severity: {e.Severity}, Message: {e.Message}";
            ValidationErrors.Add(message);
        }
    }
}