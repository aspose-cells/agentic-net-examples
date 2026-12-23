using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaProtectionCheck
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file to load.
            // If a path is supplied as a command‑line argument, use it; otherwise use a default sample file.
            string workbookPath = args.Length > 0 ? args[0] : "sample.xlsm";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project.
                VbaProject vbaProject = workbook.VbaProject;

                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Check if the VBA project is protected.
                bool isProtected = vbaProject.IsProtected;

                Console.WriteLine($"Workbook: {Path.GetFileName(workbookPath)}");
                Console.WriteLine($"VBA Project Name: {vbaProject.Name}");
                Console.WriteLine($"Is VBA Project Password Protected? {isProtected}");

                // Optional: If it is protected, you may want to attempt validation of a password.
                // This demonstrates the ValidatePassword method without exposing any real password.
                if (isProtected)
                {
                    Console.Write("Enter password to validate (or press Enter to skip): ");
                    string password = Console.ReadLine();

                    if (!string.IsNullOrEmpty(password))
                    {
                        bool valid = vbaProject.ValidatePassword(password);
                        Console.WriteLine($"Password validation result: {valid}");
                    }
                    else
                    {
                        Console.WriteLine("Password validation skipped.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}