// Title: Refresh all external data connections sequentially in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# refresh external data connections in workbook | Disable background refresh for Excel data connections using Aspose.Cells | Load Excel file, refresh all connections, and save with Aspose.Cells .NET | Iterate through DataConnections collection in Aspose.Cells C# example | How to use Workbook.RefreshAll to update external connections in C#
// Tags: Workbook.RefreshAll method Aspose.Cells | disable background refresh Aspose.Cells API | DataConnections enumeration Aspose.Cells | refresh external connections sequentially .NET | save workbook after refreshing connections Aspose

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace RefreshExternalConnectionsDemo
{
    // A C# console application that validates input paths, loads an Excel workbook with Aspose.Cells, checks for external data connections, disables background refresh for each connection, calls Workbook.RefreshAll() to refresh them synchronously, and saves the updated workbook to a specified output location while handling errors throughout.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: RefreshExternalConnectionsDemo <inputWorkbookPath> [outputWorkbookPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1
                ? args[1]
                : Path.Combine(
                    Path.GetDirectoryName(inputPath) ?? string.Empty,
                    Path.GetFileNameWithoutExtension(inputPath) + "_refreshed" + Path.GetExtension(inputPath));

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded: {inputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Check for external data connections
            if (workbook.DataConnections == null || workbook.DataConnections.Count == 0)
            {
                Console.WriteLine("No external data connections found in the workbook.");
            }
            else
            {
                Console.WriteLine($"Found {workbook.DataConnections.Count} external data connection(s).");

                // Configure each connection (e.g., disable background refresh)
                for (int i = 0; i < workbook.DataConnections.Count; i++)
                {
                    ExternalConnection connection = workbook.DataConnections[i];
                    connection.BackgroundRefresh = false;
                    Console.WriteLine($"Configured connection [{i}] - Name: {connection.Name}, SourceType: {connection.SourceType}");
                }

                // Refresh all connections synchronously using Workbook.RefreshAll()
                try
                {
                    workbook.RefreshAll();
                    Console.WriteLine("All external data connections refreshed successfully.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error refreshing data connections: {ex.Message}");
                }
            }

            // Ensure output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create output directory: {ex.Message}");
                return;
            }

            // Save the workbook after refresh
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved after refresh: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
