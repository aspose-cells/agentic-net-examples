using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;   // Required for ListObject and related types

namespace ExportTableToXml
{
    class Program
    {
        /// <summary>
        /// Exports a specific Excel table (ListObject) to an XML file using the Excel XML schema.
        /// Usage:
        ///   ExportTableToXml.exe <inputExcelPath> <outputXmlPath> <tableName>
        /// If arguments are omitted, default values are used:
        ///   input.xlsx  output.xml  MyTable
        /// </summary>
        static void Main(string[] args)
        {
            // Default parameters
            string inputPath = "input.xlsx";
            string outputPath = "output.xml";
            string tableName = "MyTable";

            // Override defaults with command‑line arguments if provided
            if (args.Length > 0) inputPath = args[0];
            if (args.Length > 1) outputPath = args[1];
            if (args.Length > 2) tableName = args[2];

            Console.WriteLine("=== Export Table to XML ===");
            Console.WriteLine($"Input Excel : {inputPath}");
            Console.WriteLine($"Output XML  : {outputPath}");
            Console.WriteLine($"Table name  : {tableName}");
            Console.WriteLine();

            try
            {
                // Verify that the input file exists
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                ListObject? targetTable = null;
                Worksheet? targetSheet = null;

                // Search all worksheets for the requested table (ListObject)
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (ListObject lo in sheet.ListObjects)
                    {
                        // Use DisplayName; some versions may not expose Name
                        string loName = lo.DisplayName ?? string.Empty;
                        if (string.Equals(loName, tableName, StringComparison.OrdinalIgnoreCase))
                        {
                            targetTable = lo;
                            targetSheet = sheet;
                            break;
                        }
                    }
                    if (targetTable != null) break;
                }

                if (targetTable == null)
                {
                    Console.Error.WriteLine($"Error: Table \"{tableName}\" was not found in any worksheet.");
                    return;
                }

                Console.WriteLine($"Table \"{tableName}\" found on worksheet \"{targetSheet!.Name}\".");

                // Obtain the XmlMap linked to the table
                XmlMap? xmlMap = targetTable.XmlMap;

                if (xmlMap == null)
                {
                    Console.Error.WriteLine("Error: The specified table is not linked to an XmlMap. Export cannot proceed.");
                    return;
                }

                Console.WriteLine($"Using XmlMap \"{xmlMap.Name}\" for export.");

                // Export the XML using the map name
                try
                {
                    workbook.ExportXml(xmlMap.Name, outputPath);
                    Console.WriteLine($"XML export completed successfully. File saved to \"{outputPath}\".");
                }
                catch (Exception exportEx)
                {
                    Console.Error.WriteLine($"Error during XML export: {exportEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Escapes a string to be a valid XML element name (basic implementation).
        /// </summary>
        private static string EscapeXmlName(string name)
        {
            // Trim and replace spaces with underscores
            string escaped = name.Trim();
            if (string.IsNullOrEmpty(escaped))
                escaped = "Unnamed";

            // XML element names cannot start with a digit
            if (char.IsDigit(escaped[0]))
                escaped = "_" + escaped;

            // Replace any illegal characters with underscore
            foreach (char c in escaped)
            {
                if (!(char.IsLetterOrDigit(c) || c == '-' || c == '_' || c == '.'))
                {
                    escaped = escaped.Replace(c, '_');
                }
            }
            return escaped;
        }
    }
}