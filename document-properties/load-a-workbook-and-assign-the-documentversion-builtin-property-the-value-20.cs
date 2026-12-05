// Title: Set the DocumentVersion built‑in property of an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set BuiltInDocumentProperties.DocumentVersion to 2.0 | How to change the DocumentVersion metadata of an Excel file using Aspose.Cells | C# code example for updating workbook DocumentVersion property with Aspose | Assign a custom document version to an .xlsx workbook via Aspose.Cells API | Save Excel workbook after modifying built‑in properties in .NET
// Tags: Aspose.Cells set document version property | C# modify built-in workbook metadata | Excel file DocumentVersion update .NET | save workbook after property change Aspose | built-in document properties manipulation Aspose.Cells | load or create workbook then set metadata C#

using System;
using System.IO;
using Aspose.Cells;

namespace DocumentVersionDemo
{
    // The example loads an existing Excel file (or creates a new workbook if the file is missing), assigns the BuiltInDocumentProperties.DocumentVersion to "2.0", and saves the workbook as output.xlsx, with error handling for robust execution.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input workbook path
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                if (File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a new workbook if the file does not exist
                    workbook = new Workbook();
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Created a new workbook.");
                }

                // Assign the DocumentVersion built‑in property
                workbook.BuiltInDocumentProperties.DocumentVersion = "2.0";
                Console.WriteLine($"DocumentVersion set to: {workbook.BuiltInDocumentProperties.DocumentVersion}");

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
