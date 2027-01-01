
// Title: Unprotect an Excel worksheet in C# with Aspose.Cells using a password from an environment variable
// Common Searches: c# aspnet unprotect excel worksheet using environment variable password aspose.cells | how to load workbook and clear sheet protection with password from env var in C# | aspose.cells remove first worksheet protection programmatically with password stored in environment variable | retrieve worksheet protection password from WORKSHEET_PASSWORD and unprotect sheet using Aspose.Cells | save unprotected Excel file after removing worksheet protection in C# aspose.cells
// Tags: Aspose.Cells remove worksheet protection C# | environment variable Excel password handling | load workbook clear sheet protection Aspose.Cells | secure worksheet password storage .NET | save workbook after clearing protection Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook, reads the worksheet password from the WORKSHEET_PASSWORD environment variable, uses Aspose.Cells to remove protection from the first worksheet, and saves the resulting unprotected workbook to a specified output file.
class Program
{
    static void Main(string[] args)
    {
        // ------------------------------------------------------------
        // Expected arguments:
        //   1. Path to the input workbook (required)
        //   2. Path to the output workbook (optional, defaults to "unprotected.xlsx")
        // ------------------------------------------------------------
        if (args.Length < 1)
        {
            Console.WriteLine("Usage: Program <input.xlsx> [output.xlsx]");
            return;
        }

        string inputPath = args[0];
        string outputPath = args.Length > 1 ? args[1] : "unprotected.xlsx";

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        // ------------------------------------------------------------
        // Retrieve the worksheet password from an environment variable.
        // This avoids hard‑coding secrets in source code.
        // ------------------------------------------------------------
        const string envVarName = "WORKSHEET_PASSWORD";
        string password = Environment.GetEnvironmentVariable(envVarName);

        if (string.IsNullOrEmpty(password))
        {
            Console.WriteLine($"Error: Environment variable \"{envVarName}\" is not set or empty.");
            return;
        }

        try
        {
            // Load the workbook from the supplied file.
            Workbook workbook = new Workbook(inputPath);

            // For demonstration we work with the first worksheet.
            // In a real scenario you might iterate over all worksheets.
            Worksheet sheet = workbook.Worksheets[0];

            Console.WriteLine($"Worksheet \"{sheet.Name}\" protected before unprotect: {sheet.IsProtected}");

            // Unprotect the worksheet using the password obtained from the environment.
            sheet.Unprotect(password);

            Console.WriteLine($"Worksheet \"{sheet.Name}\" protected after unprotect: {sheet.IsProtected}");

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Unprotected workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Propagate any exception details to the console – never hide failures.
            Console.WriteLine("An unexpected error occurred:");
            Console.WriteLine(ex.ToString());
        }
    }
}
