// Title: How to delete an external data connection from an Excel workbook by description using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells delete external connection with specific description | How to remove a data connection from an Excel file using Aspose.Cells .NET | Aspose.Cells remove workbook connection by ConnectionDescription | Iterate and delete external connections in Excel using Aspose.Cells C# | Remove unwanted external data source from .xlsx with Aspose.Cells
// Tags: Aspose.Cells remove external connection C# | Excel workbook delete data connection by description | ExternalConnectionCollection RemoveAt usage | C# iterate external connections reverse | Aspose.Cells data connections API

using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

// The example loads an Excel workbook with Aspose.Cells, iterates the ExternalConnectionCollection in reverse, compares each connection's ConnectionDescription to a target string, removes matching connections using RemoveAt, and saves the updated workbook.
class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output workbooks.
        const string inputFile = "input.xlsx";
        const string outputFile = "output.xlsx";

        // The exact description of the external connection that should be removed.
        const string targetDescription = "My Connection Description";

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputFile);

            // Get the collection of external connections.
            ExternalConnectionCollection connections = workbook.DataConnections;

            // Flag to indicate whether we removed any connection.
            bool removed = false;

            // Iterate backwards so that removal does not affect the loop index.
            for (int i = connections.Count - 1; i >= 0; i--)
            {
                ExternalConnection conn = connections[i];

                // Compare the description (case‑sensitive). Adjust as needed.
                if (string.Equals(conn.ConnectionDescription, targetDescription, StringComparison.Ordinal))
                {
                    Console.WriteLine($"Removing connection at index {i} with description: \"{conn.ConnectionDescription}\"");
                    connections.RemoveAt(i);
                    removed = true;
                }
            }

            if (!removed)
            {
                Console.WriteLine($"No external connection with description \"{targetDescription}\" was found.");
            }

            // Save the modified workbook.
            workbook.Save(outputFile);
            Console.WriteLine($"Workbook saved to \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
