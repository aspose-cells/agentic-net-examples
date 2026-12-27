// Title: C# code to validate an Excel workbook’s write‑protection password using Aspose.Cells
// Common Searches: how to check if an Excel file is write‑protected with a specific password using Aspose.Cells in C# | C# Aspose.Cells example for validating workbook write protection password without opening UI | verify Excel workbook write‑protected password programmatically with Aspose.Cells | Aspose.Cells ValidatePassword method usage for Excel write protection in C# | determine if supplied password matches Excel workbook write protection using Aspose.Cells
// Tags: Aspose.Cells ValidatePassword write protection | C# Excel workbook write protection validation | Aspose.Cells Settings.WriteProtection API | programmatic Excel write‑protected password check | validate Excel workbook password without UI

using System;
using System.IO;
using Aspose.Cells;

namespace ValidateWorkbookWritePassword
{
    // The sample loads an Excel workbook with Aspose.Cells, accesses its Settings.WriteProtection object, confirms the workbook is write‑protected, and uses ValidatePassword to verify whether the supplied password matches, outputting "True" or "False" while handling errors gracefully.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length != 2)
            {
                Console.WriteLine("Usage: ValidateWorkbookWritePassword <workbookPath> <password>");
                return;
            }

            string workbookPath = args[0];
            string passwordToValidate = args[1];

            // Verify that the file exists
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found – \"{workbookPath}\"");
                return;
            }

            try
            {
                // Load the workbook (full load; sufficient for accessing write‑protection settings)
                Workbook workbook = new Workbook(workbookPath);

                // Access the write‑protection settings
                WriteProtection writeProtection = workbook.Settings.WriteProtection;

                // If the workbook is not write‑protected, validation always fails
                if (!writeProtection.IsWriteProtected)
                {
                    Console.WriteLine("False");
                    return;
                }

                // Validate the supplied password
                bool isValid = writeProtection.ValidatePassword(passwordToValidate);

                // Output the result
                Console.WriteLine(isValid ? "True" : "False");
            }
            catch (Exception ex)
            {
                // Output error details for diagnostics and indicate validation failure
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine("False");
            }
        }
    }
}
