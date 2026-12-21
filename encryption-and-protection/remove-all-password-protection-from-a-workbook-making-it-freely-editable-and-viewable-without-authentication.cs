// Title: Remove password protection from an Excel workbook and its worksheets using Aspose.Cells for .NET
// Common Searches: how to unprotect an Excel workbook with Aspose.Cells C# when password is unknown | remove worksheet protection programmatically with Aspose.Cells .NET | Aspose.Cells C# unprotect workbook and all sheets and save as new file | C# code to strip Excel file password using Aspose.Cells library | unprotect Excel file without prompting for password using Aspose.Cells API
// Tags: Aspose.Cells workbook unprotect method C# | Aspose.Cells clear worksheet protection password | Aspose.Cells save unprotected Excel file | Aspose.Cells iterate worksheets remove protection | Aspose.Cells remove workbook password .NET

using System;
using Aspose.Cells;

// The example loads an Excel workbook with Aspose.Cells, calls Workbook.Unprotect (using a supplied or empty password), iterates through each worksheet to call Worksheet.Unprotect (falling back to clearing the Protection.Password property when needed), and saves the result as an unprotected .xlsx file.
class Program
{
    static void Main(string[] args)
    {
        if (args.Length < 1)
        {
            Console.WriteLine("Usage: Program.exe <inputWorkbookPath> [password] [outputWorkbookPath]");
            return;
        }

        string inputPath = args[0];
        string password = args.Length >= 2 ? args[1] : string.Empty;
        string outputPath = args.Length >= 3 ? args[2] : "unprotected.xlsx";

        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");

            // Attempt to remove workbook-level protection
            try
            {
                // If the workbook is protected, Unprotect will succeed with the correct password.
                // Passing an empty string works when the workbook was protected without a password.
                workbook.Unprotect(password);
                Console.WriteLine("Workbook protection removed (if any).");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Warning: Unable to unprotect workbook with provided password. {ex.Message}");
            }

            // Iterate through all worksheets and remove their protection
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                if (sheet.IsProtected)
                {
                    try
                    {
                        // Try to unprotect using the supplied password (or empty string)
                        sheet.Unprotect(password);
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" unprotected using password.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Warning: Could not unprotect worksheet \"{sheet.Name}\" with supplied password. {ex.Message}");
                        // As a fallback, clear the password property directly (works for Aspose.Cells)
                        try
                        {
                            sheet.Protection.Password = null;
                            sheet.Unprotect(); // Unprotect without password after clearing it
                            Console.WriteLine($"Worksheet \"{sheet.Name}\" unprotected by clearing password.");
                        }
                        catch (Exception innerEx)
                        {
                            Console.WriteLine($"Error: Failed to force unprotect worksheet \"{sheet.Name}\". {innerEx.Message}");
                        }
                    }
                }
                else
                {
                    Console.WriteLine($"Worksheet \"{sheet.Name}\" is not protected.");
                }
            }

            // Save the unprotected workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Unprotected workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Fatal error: {ex.Message}");
        }
    }
}
