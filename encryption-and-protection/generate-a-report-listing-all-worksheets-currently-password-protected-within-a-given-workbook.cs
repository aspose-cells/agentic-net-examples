// Title: List all password‑protected worksheets in an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: C# code to find worksheets that have a password set using Aspose.Cells | How to generate a report of protected sheets in an Excel file with Aspose.Cells | Aspose.Cells enumerate worksheets with password protection in .NET | Retrieve names of password‑protected worksheets from a workbook using C# | Check worksheet protection status with Aspose.Cells Protection.IsProtectedWithPassword
// Tags: Aspose.Cells worksheet password detection | enumerate protected worksheets C# | list password protected sheets Aspose.Cells | Excel workbook protection report .NET | read worksheet protection flag Aspose.Cells

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace WorksheetPasswordProtectionReport
{
    // The example loads an Excel workbook via Aspose.Cells, iterates through each Worksheet, uses the Protection.IsProtectedWithPassword flag to identify sheets secured with a password, collects their names, and prints a concise report showing the total sheet count and the list of password‑protected worksheets.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                string workbookPath = GetWorkbookPath(args);
                if (string.IsNullOrWhiteSpace(workbookPath))
                {
                    Console.WriteLine("No workbook path provided. Exiting.");
                    return;
                }

                // Load the workbook. Any load errors will throw and be caught below.
                Workbook workbook = new Workbook(workbookPath);

                // Collect names of worksheets that are password protected.
                List<string> protectedSheets = new List<string>();

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // The Protection object exposes IsProtectedWithPassword.
                    // It returns true only when a password has been set for the worksheet.
                    if (sheet.Protection != null && sheet.Protection.IsProtectedWithPassword)
                    {
                        protectedSheets.Add(sheet.Name);
                    }
                }

                // Output the results.
                Console.WriteLine($"Workbook: {workbookPath}");
                Console.WriteLine($"Total worksheets: {workbook.Worksheets.Count}");
                Console.WriteLine();

                if (protectedSheets.Count == 0)
                {
                    Console.WriteLine("No worksheets are protected with a password.");
                }
                else
                {
                    Console.WriteLine("Worksheets protected with a password:");
                    foreach (string name in protectedSheets)
                    {
                        Console.WriteLine($"- {name}");
                    }
                }
            }
            catch (Exception ex)
            {
                // Provide a clear error message without swallowing the exception.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Determines the workbook path either from command‑line arguments or by prompting the user.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        /// <returns>The full path to the workbook file.</returns>
        private static string GetWorkbookPath(string[] args)
        {
            if (args != null && args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                return args[0];
            }

            Console.Write("Enter the full path to the Excel workbook: ");
            return Console.ReadLine()?.Trim();
        }
    }
}
