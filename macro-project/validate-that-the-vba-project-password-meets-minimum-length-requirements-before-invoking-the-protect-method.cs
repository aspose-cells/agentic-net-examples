// Title: C# example: Validate password length before protecting a VBA project in a macro‑enabled workbook with Aspose.Cells
// Common Searches: how to enforce a minimum password length when protecting a VBA project using Aspose.Cells in C# | Aspose.Cells C# protect VBA project after validating password length | check VBA project password length before calling VbaProject.Protect in .NET | create or load .xlsm workbook and protect its VBA project with password validation using Aspose.Cells | C# code sample for password validation prior to VBA project protection with Aspose.Cells
// Tags: VbaProject.Protect password validation C# | macro-enabled workbook VBA protection Aspose.Cells | minimum password length check Aspose.Cells | load or create .xlsm workbook Aspose.Cells C# | validate VBA project password before protection | Aspose.Cells VBA project protect example

using System;
using Aspose.Cells;
using Aspose.Cells.Vba;

// The sample defines a minimum password length, validates the supplied password, loads or creates a macro‑enabled .xlsm workbook, obtains its VbaProject, protects the project with the validated password using VbaProject.Protect, confirms the protection flag, and saves the workbook.
class Program
{
    static void Main(string[] args)
    {
        // Paths for input and output workbooks
        const string inputPath = "input.xlsm";
        const string outputPath = "protected_output.xlsm";

        // Minimum password length requirement
        const int minPasswordLength = 8;

        // Password can be supplied via command‑line argument; otherwise a default is used
        string password = args.Length > 0 && !string.IsNullOrEmpty(args[0])
            ? args[0]
            : "Secret123";

        // Validate password length before attempting protection
        if (string.IsNullOrEmpty(password) || password.Length < minPasswordLength)
        {
            Console.WriteLine($"Error: VBA project password must be at least {minPasswordLength} characters long. Provided length: {password?.Length ?? 0}");
            return;
        }

        Workbook workbook;

        // Load an existing workbook if it exists; otherwise create a new macro‑enabled workbook
        if (System.IO.File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }
        }
        else
        {
            // Create a new workbook and immediately save as .xlsm to ensure a VBA project container exists
            workbook = new Workbook();
            const string tempPath = "temp.xlsm";
            try
            {
                workbook.Save(tempPath, SaveFormat.Xlsm);
                workbook = new Workbook(tempPath);
                System.IO.File.Delete(tempPath);
                Console.WriteLine("Created a new macro‑enabled workbook.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create macro‑enabled workbook: {ex.Message}");
                return;
            }
        }

        // Access the VBA project (always present for .xlsm files)
        VbaProject vbaProject = workbook.VbaProject;
        if (vbaProject == null)
        {
            Console.WriteLine("Error: Unable to obtain VbaProject from the workbook.");
            return;
        }

        // Protect the VBA project using the validated password
        try
        {
            // false => do not lock the project for viewing, just protect it
            vbaProject.Protect(false, password);
            Console.WriteLine("VBA project protected successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while protecting VBA project: {ex.Message}");
            return;
        }

        // Verify that the protection flag is set
        Console.WriteLine($"Is VBA project protected? {vbaProject.IsProtected}");

        // Save the protected workbook
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsm);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
