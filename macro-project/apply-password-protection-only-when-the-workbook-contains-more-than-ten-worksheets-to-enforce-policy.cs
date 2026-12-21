// Title: C# Aspose.Cells example: Apply password protection to an Excel workbook only when it has more than ten worksheets
// Common Searches: how to add password protection to an Excel file in C# only if it contains more than 10 sheets using Aspose.Cells | Aspose.Cells conditional workbook protection based on worksheet count in .NET | C# code to protect workbook structure with a password when sheet count exceeds a threshold | apply workbook.Protect in Aspose.Cells after checking number of worksheets | enforce Excel workbook protection policy for files with many worksheets using Aspose.Cells
// Tags: Aspose.Cells conditional workbook protection C# | protect Excel workbook structure based on sheet count | C# workbook.Protect with password when worksheets >10 | Excel policy enforcement using Aspose.Cells | save protected workbook with Aspose.Cells SaveFormat Xlsx

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookProtectionPolicy
{
    // The sample loads an Excel file with Aspose.Cells, counts its worksheets, and applies password protection to the workbook's structure and windows only when the count exceeds ten. The protected (or unprotected) workbook is then saved to the specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: WorkbookProtectionPolicy <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Determine the number of worksheets in the workbook
                int sheetCount = workbook.Worksheets.Count;
                Console.WriteLine($"Workbook contains {sheetCount} worksheet(s).");

                // Apply password protection only when there are more than ten worksheets
                if (sheetCount > 10)
                {
                    const string password = "PolicyPassword123";

                    // Protect the workbook structure (prevents adding/removing/reordering sheets)
                    // and windows (prevents hiding/unhiding windows). Both are typical for a policy.
                    workbook.Protect(ProtectionType.Structure | ProtectionType.Windows, password);

                    Console.WriteLine($"Password protection applied (Password: \"{password}\").");
                }
                else
                {
                    Console.WriteLine("Workbook does not meet the worksheet count threshold; no protection applied.");
                }

                // Save the (potentially) protected workbook to the output path
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
