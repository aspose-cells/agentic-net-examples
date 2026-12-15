// Title: Generate a CSV report of workbook names, external connection types, and connection names for all Excel files in a folder using Aspose.Cells for .NET
// Common Searches: C# code to list external data connections from all Excel files in a directory using Aspose.Cells | How to create a CSV report of workbook names and their connection types with Aspose.Cells .NET | Batch extract DataConnections from .xlsx and .xlsb files with Aspose.Cells | Export Excel workbook connection description and ID to CSV in a C# application | Aspose.Cells enumerate connections for multiple workbooks and write results to a file
// Tags: Aspose.Cells external connection enumeration | CSV report of Excel workbook connections | C# batch processing of DataConnections | extract connection type and description using Aspose.Cells | process folder of Excel files for connection metadata | generate connection summary CSV with Aspose.Cells

using System;
using System.IO;
using System.Linq;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace WorkbookConnectionExporter
{
    // The utility validates input and output paths, scans a given folder for supported Excel formats, loads each workbook with Aspose.Cells, retrieves its DataConnections collection, and writes a CSV containing the workbook name, the external connection type (enum name), and the connection description or ID. It handles workbooks without connections, logs processing errors, and safely escapes CSV fields.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: WorkbookConnectionExporter <input_folder_path> <output_csv_path>");
                return;
            }

            string inputFolder = args[0];
            string outputCsvPath = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: The folder \"{inputFolder}\" does not exist.");
                return;
            }

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(outputCsvPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to prepare output directory: {ex.Message}");
                return;
            }

            // Prepare CSV file
            try
            {
                using (var writer = new StreamWriter(outputCsvPath, false, Encoding.UTF8))
                {
                    // Write CSV header
                    writer.WriteLine("WorkbookName,ConnectionType,ConnectionName");

                    // Supported workbook extensions
                    string[] extensions = new[] { ".xlsx", ".xls", ".xlsb", ".xlsm", ".csv" };

                    // Enumerate files in the input folder
                    foreach (string filePath in Directory.GetFiles(inputFolder))
                    {
                        string ext = Path.GetExtension(filePath);
                        if (!extensions.Any(e => e.Equals(ext, StringComparison.OrdinalIgnoreCase)))
                            continue; // Skip unsupported files

                        string workbookName = Path.GetFileName(filePath);

                        try
                        {
                            // Verify the file exists before loading
                            if (!File.Exists(filePath))
                            {
                                Console.WriteLine($"File not found: {filePath}");
                                continue;
                            }

                            var workbook = new Workbook(filePath);

                            // Get external connections collection
                            ExternalConnectionCollection connections = workbook.DataConnections;

                            if (connections.Count == 0)
                            {
                                // No connections – write a line with empty connection fields
                                writer.WriteLine($"{EscapeCsv(workbookName)},,");
                            }
                            else
                            {
                                foreach (ExternalConnection conn in connections)
                                {
                                    // Connection type (enum name)
                                    string connType = conn.ClassType.ToString();

                                    // Use ConnectionDescription if available, otherwise Id
                                    string connName = !string.IsNullOrEmpty(conn.ConnectionDescription)
                                        ? conn.ConnectionDescription
                                        : conn.Id.ToString();

                                    writer.WriteLine($"{EscapeCsv(workbookName)},{EscapeCsv(connType)},{EscapeCsv(connName)}");
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            // If a workbook cannot be opened, write a line indicating the error
                            Console.WriteLine($"Failed to process \"{workbookName}\": {ex.Message}");
                            writer.WriteLine($"{EscapeCsv(workbookName)},Error,\"{EscapeCsv(ex.Message)}\"");
                        }
                    }
                }

                Console.WriteLine($"CSV file generated successfully at \"{outputCsvPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write CSV file: {ex.Message}");
            }
        }

        // Escapes a value for CSV output
        private static string EscapeCsv(string value)
        {
            if (value == null)
                return string.Empty;

            bool mustQuote = value.Contains(",") || value.Contains("\"") || value.Contains("\r") || value.Contains("\n");
            if (mustQuote)
            {
                string escaped = value.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }
            else
            {
                return value;
            }
        }
    }
}
