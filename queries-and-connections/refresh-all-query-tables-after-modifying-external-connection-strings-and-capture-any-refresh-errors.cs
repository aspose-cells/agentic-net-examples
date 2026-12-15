// Title: Update Excel external connection strings and refresh all query tables with error handling using Aspose.Cells for .NET
// Common Searches: how to change external connection strings in an Excel workbook with Aspose.Cells C# | refresh all query tables after modifying data connections using Aspose.Cells .NET | capture exceptions from Workbook.RefreshAll in Aspose.Cells | programmatically update Excel data connections and refresh queries in C# | Aspose.Cells refresh query tables and detect refresh failures
// Tags: modify external connection strings Aspose.Cells | Workbook.RefreshAll error handling | refresh query tables programmatically .NET | update Excel data connections C# | capture refresh exceptions Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace RefreshQueryTablesDemo
{
    // Loads an Excel workbook, updates each external connection string that contains a specific placeholder, calls Workbook.RefreshAll to refresh all query tables and related external data objects while catching any refresh exceptions, and saves the modified workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks.
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook.
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 1. Modify all external connection strings.
            // -----------------------------------------------------------------
            const string oldServerToken = "OLD_SERVER";
            const string newServerToken = "NEW_SERVER";

            if (workbook.DataConnections.Count == 0)
            {
                Console.WriteLine("No external connections found in the workbook.");
            }
            else
            {
                Console.WriteLine($"Found {workbook.DataConnections.Count} external connection(s). Modifying connection strings...");

                foreach (ExternalConnection conn in workbook.DataConnections)
                {
                    string original = conn.ConnectionString ?? string.Empty;
                    if (original.Contains(oldServerToken, StringComparison.OrdinalIgnoreCase))
                    {
                        string modified = original.Replace(oldServerToken, newServerToken, StringComparison.OrdinalIgnoreCase);
                        conn.ConnectionString = modified;
                        Console.WriteLine($"Connection Id {conn.Id}: connection string updated.");
                    }
                    else
                    {
                        Console.WriteLine($"Connection Id {conn.Id}: no placeholder found, string left unchanged.");
                    }
                }
            }

            // -----------------------------------------------------------------
            // 2. Refresh all query tables (and other external data objects).
            // -----------------------------------------------------------------
            bool anyRefreshError = false;
            try
            {
                // RefreshAll refreshes query tables, pivot tables, and other external data sources.
                workbook.RefreshAll();
                Console.WriteLine("All query tables refreshed successfully.");
            }
            catch (Exception ex)
            {
                anyRefreshError = true;
                Console.WriteLine($"[Exception] RefreshAll failed: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 3. Save the workbook.
            // -----------------------------------------------------------------
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 4. Final status.
            // -----------------------------------------------------------------
            if (anyRefreshError)
            {
                Console.WriteLine("Refresh completed with errors. Review the messages above for details.");
            }
            else
            {
                Console.WriteLine("Refresh completed without errors.");
            }
        }
    }
}
