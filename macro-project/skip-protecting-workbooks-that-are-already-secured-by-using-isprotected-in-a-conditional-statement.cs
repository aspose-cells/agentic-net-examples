// Title: Conditionally protect an Excel workbook and its worksheets in C# with Aspose.Cells only when they are not already secured
// Common Searches: C# Aspose.Cells check workbook.Settings.IsProtected before applying protection | skip protecting Excel worksheet in Aspose.Cells if sheet.IsProtected is true | apply password to workbook structure using Aspose.Cells only when unprotected | conditional workbook and worksheet protection with Aspose.Cells .NET | prevent duplicate Excel file protection in C# using Aspose.Cells
// Tags: Aspose.Cells conditional workbook protection | C# workbook.Settings.IsProtected usage | Aspose.Cells worksheet.IsProtected check | protect Excel workbook structure with password Aspose.Cells | skip duplicate Excel protection .NET

using System;
using System.IO;
using Aspose.Cells;

namespace ProtectWorkbookDemo
{
    // The example loads an XLSX file, uses workbook.Settings.IsProtected to determine if the workbook structure is already protected, and applies protection with a password only when needed. It then iterates through each worksheet, checks sheet.IsProtected, and protects each sheet with all protection types and a password only if the sheet is not already protected, finally saving the result to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output_protected.xlsx";

            // Password to use for protection
            const string workbookPassword = "WorkbookPwd123";
            const string worksheetPassword = "SheetPwd123";

            try
            {
                // Verify that the input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");

                // Check if the workbook structure/window is already protected
                if (workbook.Settings.IsProtected)
                {
                    Console.WriteLine("Workbook is already protected. Skipping workbook protection.");
                }
                else
                {
                    // Protect the workbook (structure and windows) with a password
                    workbook.Protect(ProtectionType.All, workbookPassword);
                    Console.WriteLine("Workbook protection applied.");
                }

                // Iterate through each worksheet and protect if not already protected
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    if (sheet.IsProtected)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" is already protected. Skipping.");
                    }
                    else
                    {
                        // Protect the worksheet with all protection types and a password
                        sheet.Protect(ProtectionType.All, worksheetPassword, null);
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" protected.");
                    }
                }

                // Save the protected workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Protected workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
