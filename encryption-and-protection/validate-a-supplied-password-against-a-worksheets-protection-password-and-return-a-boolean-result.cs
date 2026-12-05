// Title: Validate an Excel worksheet's protection password using Aspose.Cells for .NET (C#)
// Common Searches: C# code to check if an Excel worksheet is protected with a password using Aspose.Cells | How to verify worksheet protection password in Aspose.Cells for .NET | Example of using Protection.VerifyPassword method in Aspose.Cells C# | Load workbook and validate worksheet password by name or index with Aspose.Cells | Determine if Excel sheet is password‑protected and validate password in C#
// Tags: Aspose.Cells worksheet protection password verification | C# Protection.VerifyPassword usage | Excel worksheet password validation Aspose.Cells | resolve worksheet by name or index Aspose.Cells | IsProtectedWithPassword property Aspose.Cells | load workbook and check sheet protection C#

using System;
using Aspose.Cells;

namespace WorksheetPasswordValidator
{
    // The sample loads an Excel workbook, resolves a worksheet by its name or numeric index, checks whether the sheet is protected with a password, and then uses the Protection.VerifyPassword method to compare the supplied password, outputting a boolean result indicating if the password is correct.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: WorksheetPasswordValidator <workbookPath> <worksheetNameOrIndex> <password>");
                Console.WriteLine("Example: WorksheetPasswordValidator \"C:\\Data\\Book1.xlsx\" Sheet1 mySecret");
                return;
            }

            string workbookPath = args[0];
            string worksheetIdentifier = args[1];
            string passwordToCheck = args[2];

            try
            {
                // Load the workbook from the supplied path.
                Workbook workbook = new Workbook(workbookPath);

                // Resolve the worksheet either by name or by numeric index.
                Worksheet worksheet = ResolveWorksheet(workbook, worksheetIdentifier);
                if (worksheet == null)
                {
                    Console.WriteLine($"Error: Worksheet \"{worksheetIdentifier}\" not found in the workbook.");
                    return;
                }

                // The Protection object is always available; however, VerifyPassword works only
                // when the worksheet has been protected with a password.
                Protection protection = worksheet.Protection;

                // If the worksheet is not protected with a password, we can report that directly.
                if (!protection.IsProtectedWithPassword)
                {
                    Console.WriteLine("The worksheet is not protected with a password.");
                    return;
                }

                // Verify the supplied password.
                bool isPasswordCorrect = protection.VerifyPassword(passwordToCheck);

                // Output the result.
                Console.WriteLine($"Password verification result: {isPasswordCorrect}");
            }
            catch (Exception ex)
            {
                // Any exception (file not found, invalid format, etc.) is reported to the user.
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Retrieves a worksheet from the workbook based on a name or a zero‑based index string.
        /// Returns null if the worksheet cannot be found.
        /// </summary>
        private static Worksheet ResolveWorksheet(Workbook workbook, string identifier)
        {
            // Try to parse as integer index first.
            if (int.TryParse(identifier, out int index))
            {
                if (index >= 0 && index < workbook.Worksheets.Count)
                {
                    return workbook.Worksheets[index];
                }
                return null;
            }

            // Fallback to name lookup (case‑insensitive).
            foreach (Worksheet ws in workbook.Worksheets)
            {
                if (string.Equals(ws.Name, identifier, StringComparison.OrdinalIgnoreCase))
                {
                    return ws;
                }
            }

            return null;
        }
    }
}
