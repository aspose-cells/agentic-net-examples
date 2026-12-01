// Title: How to detect workbook structure protection status with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# check if Excel workbook structure is protected | Read workbook protection flag using Aspose.Cells .NET | Determine if an Excel file has a structure password with Aspose.Cells | C# code to get workbook Settings.IsProtected value | Inspect Excel workbook protection status from command line using Aspose.Cells
// Tags: Aspose.Cells workbook structure protection detection | C# Aspose.Cells workbook protection flag | Excel workbook protection status inspection .NET | protect workbook structure using Aspose.Cells API | read workbook protection status programmatically

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookProtectionDemo
{
    // The example loads a workbook (provided via command line or created on‑the‑fly), optionally protects its structure with a password, saves it, then reloads the file and uses the Settings.IsProtected property to determine whether the workbook's structure is protected, outputting the protection status and password presence to the console.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine the workbook to inspect
                string workbookPath;

                if (args.Length > 0 && File.Exists(args[0]))
                {
                    workbookPath = args[0];
                    Console.WriteLine($"Loading workbook from argument: {workbookPath}");
                }
                else
                {
                    // No valid argument supplied – create a sample workbook, protect its structure, and save it
                    workbookPath = Path.Combine(Environment.CurrentDirectory, "ProtectedSample.xlsx");
                    Console.WriteLine($"No valid input file provided. Creating a sample workbook at: {workbookPath}");

                    // Create a new workbook with a single worksheet
                    Workbook sampleWorkbook = new Workbook();

                    // Protect the workbook's structure with a password
                    // ProtectionType.Structure protects the workbook's sheet order, addition, deletion, etc.
                    sampleWorkbook.Protect(ProtectionType.Structure, "samplePassword");

                    // Save the protected workbook
                    sampleWorkbook.Save(workbookPath, SaveFormat.Xlsx);
                }

                // Load the workbook (protected or unprotected)
                Workbook workbook = new Workbook(workbookPath);

                // Check if the workbook's structure (or window) is protected
                bool isStructureProtected = workbook.Settings.IsProtected;

                Console.WriteLine($"Workbook structure protected: {isStructureProtected}");

                // Additional information: indicate whether a password is set (if protected)
                if (isStructureProtected)
                {
                    // The Settings.Password property returns the password if set; otherwise null/empty
                    string password = workbook.Settings.Password;
                    Console.WriteLine($"Password is {(string.IsNullOrEmpty(password) ? "not set" : "set (hidden)")}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
