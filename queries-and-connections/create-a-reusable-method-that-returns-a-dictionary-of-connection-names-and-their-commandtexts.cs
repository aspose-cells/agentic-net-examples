// Title: C# method to extract external data connection names and their command texts from an Excel workbook using Aspose.Cells
// Common Searches: how to list external data connections and their command text in an Excel file using Aspose.Cells C# | retrieve DataConnections command property from a workbook with Aspose.Cells API | C# code to get connection name and SQL query from Excel external connections via Aspose | Aspose.Cells get external connection command strings from .xlsx in .NET | enumerate workbook data connections and handle duplicate names using Aspose.Cells
// Tags: Aspose.Cells external connections command extraction | C# dictionary of connection name to command text | Excel DataConnections enumeration with Aspose | duplicate connection name resolution Aspose.Cells | load workbook external connections C#

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsConnectionInfo
{
    // The GetConnectionCommands method validates the provided workbook path, loads the Excel file with Aspose.Cells, accesses its DataConnections collection, and iterates through each ExternalConnection to capture the Name and Command properties. It builds a case‑insensitive dictionary that maps unique connection names to their command texts, automatically resolving duplicate names by appending an index, and returns the populated dictionary.
    class Program
    {
        /// <param name="workbookPath">Full path to the Excel workbook.</param>
        /// <returns>Dictionary of connection name → command text.</returns>
        static Dictionary<string, string> GetConnectionCommands(string workbookPath)
        {
            if (string.IsNullOrWhiteSpace(workbookPath))
                throw new ArgumentException("Workbook path must be a non‑empty string.", nameof(workbookPath));

            if (!File.Exists(workbookPath))
                throw new FileNotFoundException($"Workbook file not found: {workbookPath}");

            // Load the workbook
            Workbook workbook = new Workbook(workbookPath);

            // Access the collection of external connections
            ExternalConnectionCollection connections = workbook.DataConnections;

            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            // Iterate through each connection and capture its Command text
            for (int i = 0; i < connections.Count; i++)
            {
                ExternalConnection conn = connections[i];

                // The Command property is defined on the base ExternalConnection class
                // (overridden by specific types such as DBConnection, WebQueryConnection, etc.)
                string commandText = conn.Command ?? string.Empty;

                // Use the connection's Name as the dictionary key
                string connectionName = conn.Name ?? $"Connection_{i}";

                // Avoid duplicate keys – if a duplicate name exists, append an index
                string uniqueName = connectionName;
                int duplicateCounter = 1;
                while (result.ContainsKey(uniqueName))
                {
                    uniqueName = $"{connectionName}_{duplicateCounter}";
                    duplicateCounter++;
                }

                result[uniqueName] = commandText;
            }

            return result;
        }

        static void Main(string[] args)
        {
            try
            {
                // Determine workbook path: first command‑line argument or a default sample file.
                string workbookPath = args.Length > 0 ? args[0] : "SampleWorkbook.xlsx";

                Console.WriteLine($"Loading workbook: {workbookPath}");

                Dictionary<string, string> connectionCommands = GetConnectionCommands(workbookPath);

                if (connectionCommands.Count == 0)
                {
                    Console.WriteLine("No external data connections were found in the workbook.");
                }
                else
                {
                    Console.WriteLine("External Data Connections and their Command texts:");
                    foreach (var kvp in connectionCommands)
                    {
                        Console.WriteLine($"- Name: {kvp.Key}");
                        Console.WriteLine($"  CommandText: {(string.IsNullOrEmpty(kvp.Value) ? "(empty)" : kvp.Value)}");
                        Console.WriteLine();
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
