// Title: Protect a shared Excel workbook with a password and save it using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells protect shared workbook with password and save as new file | How to apply password protection to a shared mode Excel workbook using Aspose.Cells | Aspose.Cells ProtectSharedWorkbook method example in .NET | Saving a password‑protected shared workbook with Aspose.Cells C# | Verify workbook protection status after using ProtectSharedWorkbook in C#
// Tags: Aspose.Cells ProtectSharedWorkbook API usage | apply password to shared Excel workbook .NET | export shared workbook with password Aspose.Cells C# | shared workbook protection via Aspose.Cells | retrieve IsProtected flag after workbook protection C#

using System;
using System.IO;
using Aspose.Cells;

namespace ProtectSharedWorkbookDemo
{
    // The example loads an existing Excel file (or creates a placeholder if missing), puts the workbook into shared mode, applies password protection using the ProtectSharedWorkbook method, saves the protected workbook to a new file, and then reloads it to confirm the protection flag.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "SharedWorkbook.xlsx";
            const string outputPath = "ProtectedSharedWorkbook.xlsx";
            const string password = "MySecretPassword";

            try
            {
                // Ensure the input workbook exists; create a simple one if it does not.
                if (!File.Exists(inputPath))
                {
                    var placeholder = new Workbook();
                    placeholder.Save(inputPath);
                    Console.WriteLine($"Created placeholder workbook at \"{inputPath}\".");
                }

                // Load the existing workbook.
                var workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");

                // Protect the shared workbook with a password.
                // The workbook must be in shared mode; ProtectSharedWorkbook handles this internally.
                workbook.ProtectSharedWorkbook(password);
                Console.WriteLine($"Shared workbook protected with password \"{password}\".");

                // Save the protected workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Protected workbook saved to \"{outputPath}\".");

                // Optional verification: reload the saved file and report its protection status.
                var verifyWb = new Workbook(outputPath);
                bool isProtected = verifyWb.Settings.IsProtected;
                Console.WriteLine($"Verification: Workbook protection status = {isProtected}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
