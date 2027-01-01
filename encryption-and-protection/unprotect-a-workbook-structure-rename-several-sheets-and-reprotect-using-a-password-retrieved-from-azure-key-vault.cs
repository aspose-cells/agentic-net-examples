// Title: Unprotect Excel workbook structure, rename worksheets from JSON, and re‑protect with Azure Key Vault password using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# unprotect workbook structure with password from Azure Key Vault | Rename Excel sheets using a JSON mapping file in Aspose.Cells | How to protect Excel workbook structure after renaming worksheets in .NET | Load workbook password from environment variable for Aspose.Cells protection | C# program to change sheet names and re‑apply structure protection with Aspose.Cells
// Tags: unprotect workbook structure Aspose.Cells | rename worksheets using JSON Aspose.Cells | protect workbook structure with password Aspose.Cells | retrieve Azure Key Vault secret for Excel protection | C# environment variable workbook password | save workbook as XLSX Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using Aspose.Cells;

// The example loads an .xlsx file with Aspose.Cells, obtains the workbook protection password from the WORKBOOK_PASSWORD environment variable (simulating Azure Key Vault), unprotects the workbook structure, optionally renames sheets based on a JSON mapping file or defaults to predefined names, re‑applies structure protection using the same password, and saves the modified workbook to the specified output path.
class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        // 0 - Path to the input workbook (e.g., "input.xlsx")
        // 1 - Path to the output workbook (e.g., "output.xlsx")
        // 2 - (Optional) Path to a JSON file that maps old sheet names to new names
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program <inputWorkbookPath> <outputWorkbookPath> [sheetRenameMapJson]");
            Console.WriteLine("Optional: Provide a JSON file mapping old sheet names to new names, e.g., {\"Old1\":\"New1\",\"Old2\":\"New2\"}");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];
        string renameMapPath = args.Length >= 3 ? args[2] : null;

        // -----------------------------------------------------------------
        // Retrieve the workbook protection password
        // -----------------------------------------------------------------
        // In a real scenario this could be fetched from Azure Key Vault.
        // For compilation without Azure SDK we read it from an environment variable.
        string password = Environment.GetEnvironmentVariable("WORKBOOK_PASSWORD") ?? string.Empty;
        if (string.IsNullOrEmpty(password))
        {
            Console.WriteLine("Warning: No password supplied. Workbook will be processed without protection.");
        }
        else
        {
            Console.WriteLine("Password retrieved from environment variable.");
        }

        // -----------------------------------------------------------------
        // Load the workbook
        // -----------------------------------------------------------------
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input workbook not found at '{inputPath}'.");
            return;
        }

        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
            Console.WriteLine($"Workbook loaded from '{inputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // Unprotect the workbook structure using the retrieved password
        // -----------------------------------------------------------------
        try
        {
            if (!string.IsNullOrEmpty(password))
            {
                workbook.Unprotect(password);
                Console.WriteLine("Workbook structure unprotected successfully.");
            }
            else
            {
                Console.WriteLine("Skipping unprotect step because password is empty.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to unprotect workbook: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // Rename worksheets
        // -----------------------------------------------------------------
        try
        {
            if (!string.IsNullOrEmpty(renameMapPath) && File.Exists(renameMapPath))
            {
                // Load mapping from JSON file
                var json = File.ReadAllText(renameMapPath);
                var renameMap = JsonSerializer.Deserialize<Dictionary<string, string>>(json);

                foreach (var kvp in renameMap)
                {
                    var sheet = workbook.Worksheets.FirstOrDefault(ws =>
                        ws.Name.Equals(kvp.Key, StringComparison.OrdinalIgnoreCase));
                    if (sheet != null)
                    {
                        sheet.Name = kvp.Value;
                        Console.WriteLine($"Renamed sheet '{kvp.Key}' to '{kvp.Value}'.");
                    }
                    else
                    {
                        Console.WriteLine($"Sheet '{kvp.Key}' not found; cannot rename.");
                    }
                }
            }
            else
            {
                // Default renaming: rename first three sheets if they exist
                if (workbook.Worksheets.Count > 0) workbook.Worksheets[0].Name = "SheetOne";
                if (workbook.Worksheets.Count > 1) workbook.Worksheets[1].Name = "SheetTwo";
                if (workbook.Worksheets.Count > 2) workbook.Worksheets[2].Name = "SheetThree";
                Console.WriteLine("Renamed first three sheets to default names (SheetOne, SheetTwo, SheetThree).");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while renaming sheets: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // Re‑protect the workbook structure with the same password
        // -----------------------------------------------------------------
        try
        {
            if (!string.IsNullOrEmpty(password))
            {
                // ProtectionType.Structure protects the workbook's structure (sheet add/delete/rename)
                workbook.Protect(ProtectionType.Structure, password);
                Console.WriteLine("Workbook structure re‑protected successfully.");
            }
            else
            {
                Console.WriteLine("Skipping protect step because password is empty.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to protect workbook: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // Save the modified workbook
        // -----------------------------------------------------------------
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Modified workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
