// Title: Load an Excel workbook from a file path and enumerate its DataConnections using Aspose.Cells for .NET
// Common Searches: how to load an Excel file from a path and list its data connections with Aspose.Cells C# | retrieve external connections from a workbook using Aspose.Cells .NET API | C# code to get DataConnections collection after opening an Excel workbook | enumerate DataConnections in an Excel file with Aspose.Cells for .NET | Aspose.Cells example for reading workbook data connections from disk
// Tags: open Excel workbook by file path Aspose.Cells | access workbook external data sources C# | loop through workbook connections .NET | print connection attributes Aspose.Cells | check file existence before workbook load

using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

// The sample reads an Excel file path from arguments or user input, verifies the file exists, loads it into an Aspose.Cells Workbook, accesses the workbook's DataConnections collection, and prints each connection's name, class type, source type, and command.
class Program
{
    static void Main(string[] args)
    {
        // Determine the workbook file path
        string filePath;
        if (args.Length > 0)
        {
            filePath = args[0];
        }
        else
        {
            Console.Write("Enter the full path to the Excel file: ");
            filePath = Console.ReadLine();
        }

        if (string.IsNullOrWhiteSpace(filePath))
        {
            Console.WriteLine("No file path provided. Exiting.");
            return;
        }

        if (!System.IO.File.Exists(filePath))
        {
            Console.WriteLine($"File not found: {filePath}");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(filePath);

            // Obtain the DataConnections collection
            ExternalConnectionCollection dataConnections = workbook.DataConnections;

            // Display information about each connection
            Console.WriteLine($"DataConnections count: {dataConnections.Count}");
            for (int i = 0; i < dataConnections.Count; i++)
            {
                ExternalConnection conn = dataConnections[i];
                Console.WriteLine($"Connection {i + 1}:");
                Console.WriteLine($"  Name       : {conn.Name}");
                Console.WriteLine($"  Class Type : {conn.ClassType}");
                Console.WriteLine($"  Source Type: {conn.SourceType}");
                Console.WriteLine($"  Command    : {conn.Command}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
