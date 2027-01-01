using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Expect at least two source files and one destination file.
        // Usage: Program.exe source1.xlsx source2.xlsx [source3.xlsx ...] destination.xlsx
        if (args.Length < 3)
        {
            Console.WriteLine("Usage: Program.exe <source1.xlsx> <source2.xlsx> [<sourceN.xlsx> ...] <destination.xlsx>");
            return;
        }

        // The last argument is the output file; all preceding arguments are source files.
        string destinationPath = args[args.Length - 1];
        string[] sourcePaths = new string[args.Length - 1];
        Array.Copy(args, sourcePaths, args.Length - 1);

        // Validate source files exist.
        foreach (var src in sourcePaths)
        {
            if (!File.Exists(src))
            {
                Console.WriteLine($"Error: Source file not found: {src}");
                return;
            }
        }

        try
        {
            // Load the first workbook which will become the merged workbook.
            using (Workbook mergedWorkbook = new Workbook(sourcePaths[0]))
            {
                // Merge remaining workbooks into the first one.
                for (int i = 1; i < sourcePaths.Length; i++)
                {
                    using (Workbook wbToMerge = new Workbook(sourcePaths[i]))
                    {
                        // Combine adds worksheets from wbToMerge into mergedWorkbook.
                        mergedWorkbook.Combine(wbToMerge);
                    }
                }

                // Build a descriptive title that lists the combined source file names.
                string title = "Combined Workbook: " + string.Join(", ", sourcePaths.Select(p => Path.GetFileName(p)));

                // Assign the title to the built‑in document properties.
                mergedWorkbook.BuiltInDocumentProperties.Title = title;

                // Optionally, also set the application name to indicate this was done via Aspose.Cells.
                mergedWorkbook.BuiltInDocumentProperties.NameOfApplication = "Aspose.Cells Merge Utility";

                // Save the merged workbook.
                mergedWorkbook.Save(destinationPath, SaveFormat.Xlsx);
                Console.WriteLine($"Merged workbook saved to: {destinationPath}");
                Console.WriteLine($"Title property set to: \"{title}\"");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during merging:");
            Console.WriteLine(ex.Message);
        }
    }
}