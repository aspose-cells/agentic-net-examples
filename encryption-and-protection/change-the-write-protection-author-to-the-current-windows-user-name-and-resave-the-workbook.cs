// Title: Update Excel workbook write‑protection author to the current Windows user and save with Aspose.Cells for .NET
// Common Searches: how to change the write protection author of an Excel file using Aspose.Cells in C# | C# code to set workbook write protection author to Environment.UserName with Aspose.Cells | Aspose.Cells update write protection author and save workbook programmatically | replace Excel write protection author with logged‑in Windows user using Aspose.Cells .NET | command line tool to modify Excel write protection author with Aspose.Cells
// Tags: Aspose.Cells write protection author update | C# modify Excel protection author | save workbook after protection change Aspose.Cells | environment.username Excel author property | command line Excel protection update .NET

using System;
using System.IO;
using Aspose.Cells;

namespace WriteProtectionAuthorUpdater
{
    // The example loads an Excel workbook with Aspose.Cells, retrieves the current Windows user name via Environment.UserName, assigns it to workbook.Settings.WriteProtection.Author, and then saves the workbook (overwriting the original or to a new file) in XLSX format.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 1 || args.Length > 2)
                {
                    Console.WriteLine("Usage: WriteProtectionAuthorUpdater <inputWorkbookPath> [outputWorkbookPath]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Determine output path
                string outputPath;
                if (args.Length == 2)
                {
                    outputPath = args[1];
                }
                else
                {
                    // Overwrite the original file
                    outputPath = inputPath;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Get the current Windows user name
                string currentUser = Environment.UserName;

                // Update the write protection author
                WriteProtection writeProtection = workbook.Settings.WriteProtection;
                writeProtection.Author = currentUser;

                // Optionally, you can keep existing password/recommendReadOnly settings unchanged
                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully updated write protection author to \"{currentUser}\".");
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
