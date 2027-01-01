// Title: How to set PreserveFormatting = true for every QueryTable in all worksheets using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set PreserveFormatting on all QueryTables in a workbook | Iterate through worksheets to enable PreserveFormatting for Excel data connections with Aspose.Cells | Batch update QueryTable PreserveFormatting property using Aspose.Cells .NET API | C# example to preserve formatting of query tables when refreshing Excel connections with Aspose.Cells | Save workbook after modifying QueryTable PreserveFormatting across multiple sheets in Aspose.Cells
// Tags: Aspose.Cells QueryTable PreserveFormatting property | C# iterate worksheets QueryTables | batch modify Excel data connection settings Aspose.Cells | set preserve formatting for query tables .NET | update QueryTable properties across workbook

using System;
using System.IO;
using Aspose.Cells;

// This C# program loads an Excel workbook with Aspose.Cells, loops through every worksheet and each QueryTable it contains, sets the PreserveFormatting property to true, reports the number of tables processed, and saves the modified workbook to a new file (adding a suffix if no output path is supplied).
class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length == 0)
        {
            Console.WriteLine("Error: No input workbook path supplied.");
            Console.WriteLine("Usage: Program.exe <inputWorkbookPath> [outputWorkbookPath]");
            return;
        }

        string inputPath = args[0];
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        // Determine output path
        string outputPath;
        if (args.Length >= 2)
        {
            outputPath = args[1];
        }
        else
        {
            // Append suffix to original file name
            string dir = Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory();
            string nameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
            string ext = Path.GetExtension(inputPath);
            outputPath = Path.Combine(dir, $"{nameWithoutExt}_PreserveFormatting{ext}");
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");
            Console.WriteLine($"Worksheets count: {workbook.Worksheets.Count}");

            int totalQueryTables = 0;
            int modifiedCount = 0;

            // Iterate through each worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                QueryTableCollection qTables = sheet.QueryTables;
                if (qTables == null || qTables.Count == 0)
                {
                    // No query tables on this sheet
                    continue;
                }

                totalQueryTables += qTables.Count;

                // Iterate through each QueryTable in the current worksheet
                for (int i = 0; i < qTables.Count; i++)
                {
                    QueryTable qt = qTables[i];
                    if (qt == null)
                    {
                        continue;
                    }

                    // Set PreserveFormatting to true
                    qt.PreserveFormatting = true;
                    modifiedCount++;

                    Console.WriteLine($"Worksheet \"{sheet.Name}\": QueryTable \"{qt.Name}\" (Index {i}) - PreserveFormatting set to true.");
                }
            }

            Console.WriteLine($"Total QueryTables found: {totalQueryTables}");
            Console.WriteLine($"QueryTables modified: {modifiedCount}");

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved with updated settings to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An exception occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
