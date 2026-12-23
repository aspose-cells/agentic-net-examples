// Title: Detect hidden and password‑protected worksheets in an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: how to list hidden and password protected worksheets in an Excel file using Aspose.Cells C# | Aspose.Cells C# code to find worksheets that are both hidden and protected | enumerate concealed protected sheets in .xlsx with Aspose.Cells .NET | check worksheet visibility and protection status in C# using Aspose.Cells | retrieve names of hidden protected Excel worksheets programmatically
// Tags: detect hidden worksheets Aspose.Cells | enumerate password protected sheets C# | list hidden protected worksheets .xlsx | Aspose.Cells worksheet protection status | Excel hidden sheet detection .NET

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace HiddenProtectedWorksheetDetector
{
    // Loads an Excel workbook with Aspose.Cells, iterates through each worksheet, determines if a sheet is hidden (IsVisible false) and protected (password‑protected or IsProtected), collects the names of such sheets, and outputs the list or a message when none are found.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path
            string workbookPath = args.Length > 0 ? args[0] : string.Empty;

            if (string.IsNullOrWhiteSpace(workbookPath))
            {
                Console.Write("Enter the full path to the Excel workbook: ");
                workbookPath = Console.ReadLine()?.Trim();
            }

            if (string.IsNullOrWhiteSpace(workbookPath) || !File.Exists(workbookPath))
            {
                Console.WriteLine("Error: The specified file does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // List to hold names of hidden & protected worksheets
                List<string> hiddenProtectedSheets = new List<string>();

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // A worksheet is considered hidden when IsVisible is false
                    bool isHidden = !sheet.IsVisible;

                    // Protection information is accessed via the Protection property.
                    // We consider a sheet protected if it is password‑protected.
                    // The IsProtectedWithPassword property indicates this state.
                    bool isPasswordProtected = sheet.Protection != null && sheet.Protection.IsProtectedWithPassword;

                    // Some worksheets may be protected without a password.
                    // Aspose.Cells also provides the IsProtected property (available in newer versions).
                    // We'll attempt to use it via a safe check.
                    bool isProtected = isPasswordProtected;
                    try
                    {
                        // If the IsProtected property exists, include its value.
                        // This uses reflection to avoid compile‑time errors on older SDK versions.
                        var isProtectedProp = sheet.Protection.GetType().GetProperty("IsProtected");
                        if (isProtectedProp != null)
                        {
                            object val = isProtectedProp.GetValue(sheet.Protection);
                            if (val is bool b && b)
                                isProtected = true;
                        }
                    }
                    catch
                    {
                        // Ignore any reflection issues; we already have password‑protected status.
                    }

                    if (isHidden && isProtected)
                    {
                        hiddenProtectedSheets.Add(sheet.Name);
                    }
                }

                // Output results
                if (hiddenProtectedSheets.Count == 0)
                {
                    Console.WriteLine("No hidden protected worksheets were found in the workbook.");
                }
                else
                {
                    Console.WriteLine("Hidden protected worksheets detected:");
                    foreach (string name in hiddenProtectedSheets)
                    {
                        Console.WriteLine($"- {name}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }
    }
}
