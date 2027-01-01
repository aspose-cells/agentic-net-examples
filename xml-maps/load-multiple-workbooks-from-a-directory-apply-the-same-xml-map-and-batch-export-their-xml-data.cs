using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

namespace BatchXmlExport
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected arguments:
        ///   0 - Path to the directory containing Excel workbooks (*.xlsx, *.xls, *.xlsm)
        ///   1 - Path to the XML schema (XSD) file that defines the XmlMap to be applied
        ///   2 - (Optional) Output directory for the exported XML files. If omitted, XML files are placed next to their source workbooks.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: BatchXmlExport <workbooks_folder> <xml_schema_file> [output_folder]");
                return;
            }

            string workbooksFolder = args[0];
            string xmlSchemaPath = args[1];
            string outputFolder = args.Length >= 3 ? args[2] : null;

            if (!Directory.Exists(workbooksFolder))
            {
                Console.WriteLine($"Error: The specified workbooks folder does not exist: {workbooksFolder}");
                return;
            }

            if (!File.Exists(xmlSchemaPath))
            {
                Console.WriteLine($"Error: The specified XML schema file does not exist: {xmlSchemaPath}");
                return;
            }

            if (outputFolder != null && !Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error: Unable to create output folder '{outputFolder}'. {ex.Message}");
                    return;
                }
            }

            // Load the XML schema once – the content is needed only for adding the map.
            string xmlSchemaContent;
            try
            {
                xmlSchemaContent = File.ReadAllText(xmlSchemaPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading XML schema file: {ex.Message}");
                return;
            }

            // Gather all supported workbook files.
            string[] supportedExtensions = new[] { ".xlsx", ".xls", ".xlsm", ".xlsb" };
            List<string> workbookFiles = new List<string>();
            foreach (var ext in supportedExtensions)
            {
                workbookFiles.AddRange(Directory.GetFiles(workbooksFolder, "*" + ext, SearchOption.TopDirectoryOnly));
            }

            if (workbookFiles.Count == 0)
            {
                Console.WriteLine("No workbook files found in the specified folder.");
                return;
            }

            Console.WriteLine($"Found {workbookFiles.Count} workbook(s). Beginning batch processing...");

            foreach (var workbookPath in workbookFiles)
            {
                Console.WriteLine($"\nProcessing: {Path.GetFileName(workbookPath)}");
                try
                {
                    // Load the workbook.
                    Workbook wb = new Workbook(workbookPath);

                    // Ensure the workbook has at least one worksheet (required for XmlMap operations).
                    if (wb.Worksheets.Count == 0)
                    {
                        Console.WriteLine("  Skipped: Workbook contains no worksheets.");
                        continue;
                    }

                    // Check if the XmlMap already exists (by name). If not, add it.
                    XmlMap xmlMap = null;
                    foreach (XmlMap existingMap in wb.Worksheets.XmlMaps)
                    {
                        if (existingMap.Name.Equals(Path.GetFileNameWithoutExtension(xmlSchemaPath), StringComparison.OrdinalIgnoreCase))
                        {
                            xmlMap = existingMap;
                            break;
                        }
                    }

                    if (xmlMap == null)
                    {
                        // Add the XmlMap using the schema content.
                        // The Add method expects a URL or file path; we can write the schema to a temporary file.
                        string tempSchemaFile = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xsd");
                        File.WriteAllText(tempSchemaFile, xmlSchemaContent);
                        int mapIndex = wb.Worksheets.XmlMaps.Add(tempSchemaFile);
                        xmlMap = wb.Worksheets.XmlMaps[mapIndex];
                        // Clean up the temporary file.
                        File.Delete(tempSchemaFile);
                        Console.WriteLine($"  XmlMap added with name: {xmlMap.Name}");
                    }
                    else
                    {
                        Console.WriteLine($"  Existing XmlMap found with name: {xmlMap.Name}");
                    }

                    // Determine output XML file path.
                    string outputXmlPath;
                    if (outputFolder != null)
                    {
                        string xmlFileName = Path.GetFileNameWithoutExtension(workbookPath) + ".xml";
                        outputXmlPath = Path.Combine(outputFolder, xmlFileName);
                    }
                    else
                    {
                        outputXmlPath = Path.ChangeExtension(workbookPath, ".xml");
                    }

                    // Export the XML data using the map's name.
                    wb.ExportXml(xmlMap.Name, outputXmlPath);
                    Console.WriteLine($"  Exported XML to: {outputXmlPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing workbook '{workbookPath}': {ex.Message}");
                }
            }

            Console.WriteLine("\nBatch processing completed.");
        }
    }
}