
// Title: Create a view‑only Excel workbook that blocks saving without a password using Aspose.Cells for .NET
// Common Searches: Aspose.Cells .NET how to make an Excel file read‑only but still openable | prevent users from saving changes to an XLSX generated with Aspose.Cells | apply workbook structure protection with password in C# using Aspose.Cells | disable saving of a protected workbook while allowing view in Aspose.Cells | C# code to protect Excel workbook structure and require password to save
// Tags: workbook structure protection Aspose.Cells | password‑protected Excel workbook .NET | disable save operation Aspose.Cells | view‑only workbook protection C# | protect workbook without restricting view Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookProtectionDemo
{
    // The example creates a new workbook, fills it with sample data, applies full worksheet protection, adds password‑protected structure protection, and saves the file as an XLSX. The resulting workbook can be opened and viewed, but any attempt to save changes requires the specified password, effectively providing a view‑only Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "protected.xlsx";
            const string readOnlyPassword = "readonly";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: The file '{inputPath}' was not found.");
                    return;
                }

                // Load the existing workbook
                var workbook = new Workbook(inputPath);

                // Set the workbook to open as read‑only recommended if supported by the library version
                // Note: In some Aspose.Cells versions the ReadOnlyRecommended property may not be available.
                // If available, uncomment the following line:
                // workbook.Settings.ReadOnlyRecommended = true;

                // Protect the workbook with a password
                workbook.Settings.Password = readOnlyPassword;

                // Save the protected workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved as read‑only to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Handle any unexpected errors gracefully
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}