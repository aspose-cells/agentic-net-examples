using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.ExternalConnections;

namespace UpdatePivotOdbcConnection
{
    class Program
    {
        /// <summary>
        /// Updates the ODBC connection string of all PivotTables in a workbook to point to a new server.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the source workbook (e.g., "input.xlsx").
        /// args[1] - Path where the updated workbook will be saved (e.g., "output.xlsx").
        /// args[2] - New server name or address that should replace the old server in the ODBC connection string.
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: UpdatePivotOdbcConnection <sourceWorkbook> <targetWorkbook> <newServer>");
                Console.WriteLine("Example: UpdatePivotOdbcConnection input.xlsx output.xlsx NewServerName");
                return;
            }

            string sourcePath = args[0];
            string targetPath = args[1];
            string newServer = args[2];

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source workbook not found at '{sourcePath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(sourcePath);
                bool anyPivotUpdated = false;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all PivotTables on the worksheet
                    foreach (PivotTable pivot in sheet.PivotTables)
                    {
                        // Get the external connections that the PivotTable uses as its source data
                        ExternalConnection[] connections = pivot.GetSourceDataConnections();

                        if (connections == null || connections.Length == 0)
                        {
                            Console.WriteLine($"Worksheet '{sheet.Name}' PivotTable '{pivot.Name}' has no external connections.");
                            continue;
                        }

                        foreach (ExternalConnection conn in connections)
                        {
                            try
                            {
                                // Use the generic ConnectionString property (works for ODBC, OLEDB, etc.)
                                string originalConnStr = conn.ConnectionString;
                                if (string.IsNullOrEmpty(originalConnStr))
                                {
                                    Console.WriteLine($"Connection '{conn.Name}' does not contain a connection string. Skipping.");
                                    continue;
                                }

                                // Update only if the string appears to be ODBC (contains typical ODBC keywords)
                                if (!originalConnStr.Contains("Driver=", StringComparison.OrdinalIgnoreCase) &&
                                    !originalConnStr.Contains("Provider=", StringComparison.OrdinalIgnoreCase))
                                {
                                    Console.WriteLine($"Connection '{conn.Name}' does not appear to be an ODBC connection. Skipping.");
                                    continue;
                                }

                                // Replace the server part using a simple heuristic
                                string updatedConnStr = ReplaceServerInConnectionString(originalConnStr, newServer);

                                // Apply the new connection string
                                conn.ConnectionString = updatedConnStr;
                                Console.WriteLine($"Updated ODBC connection string for PivotTable '{pivot.Name}' on sheet '{sheet.Name}'.");
                                anyPivotUpdated = true;
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine($"Failed to update connection '{conn.Name}': {ex.Message}");
                            }
                        }
                    }
                }

                if (anyPivotUpdated)
                {
                    try
                    {
                        // Ensure the target directory exists
                        string targetDir = Path.GetDirectoryName(Path.GetFullPath(targetPath));
                        if (!string.IsNullOrEmpty(targetDir) && !Directory.Exists(targetDir))
                        {
                            Directory.CreateDirectory(targetDir);
                        }

                        // Save the modified workbook
                        workbook.Save(targetPath);
                        Console.WriteLine($"Workbook saved with updated connections to '{targetPath}'.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error saving workbook: {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine("No ODBC connections were found/updated. Workbook was not saved.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Replaces the server name in an ODBC connection string with a new server name.
        /// Handles common keywords: Server, Data Source, Host.
        /// </summary>
        /// <param name="connectionString">Original ODBC connection string.</param>
        /// <param name="newServer">New server name or address.</param>
        /// <returns>Modified connection string.</returns>
        private static string ReplaceServerInConnectionString(string connectionString, string newServer)
        {
            // Split the connection string into key=value parts
            string[] parts = connectionString.Split(';');
            for (int i = 0; i < parts.Length; i++)
            {
                string part = parts[i].Trim();
                if (part.Length == 0) continue;

                // Identify server related keys (case‑insensitive)
                if (part.StartsWith("Server=", StringComparison.OrdinalIgnoreCase) ||
                    part.StartsWith("Data Source=", StringComparison.OrdinalIgnoreCase) ||
                    part.StartsWith("Host=", StringComparison.OrdinalIgnoreCase))
                {
                    int idx = part.IndexOf('=');
                    if (idx > -1 && idx < part.Length - 1)
                    {
                        string key = part.Substring(0, idx);
                        parts[i] = $"{key}={newServer}";
                    }
                }
            }

            // Re‑assemble the connection string
            return string.Join(";", parts);
        }
    }
}