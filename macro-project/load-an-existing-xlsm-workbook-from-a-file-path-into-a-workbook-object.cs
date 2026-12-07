// Title: Load a macro‑enabled XLSM workbook from a file path using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells open existing XLSM workbook from a specific file path | How to read a macro‑enabled Excel file with Aspose.Cells .NET | Load XLSM file into Workbook object and check for macros in C# | Aspose.Cells Workbook constructor with file path for macro‑enabled workbooks | Validate file existence before loading an XLSM using Aspose.Cells in C#
// Tags: load XLSM workbook Aspose.Cells | macro-enabled Excel loading C# | Workbook(string) constructor file path detection | detect macros with workbook.HasMacro | pre‑load file existence verification

using System;
using System.IO;
using Aspose.Cells;

// The example determines the XLSM file path (from a command‑line argument or a default location), verifies the file exists, creates a Workbook instance using the path (which auto‑detects the macro‑enabled format), and then outputs the worksheet count and whether macros are present, while handling any loading exceptions.
class Program
{
    static void Main(string[] args)
    {
        // Determine the XLSM file path.
        // If a path is supplied as a command‑line argument it will be used,
        // otherwise a default file name in the current directory is assumed.
        string filePath;
        if (args.Length > 0)
        {
            filePath = args[0];
        }
        else
        {
            // TODO: Replace "Sample.xlsm" with the actual file name you want to load.
            filePath = Path.Combine(Environment.CurrentDirectory, "Sample.xlsm");
        }

        // Verify that the file exists before attempting to load it.
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: File not found at '{filePath}'.");
            return;
        }

        try
        {
            // Load the existing XLSM workbook.
            // The Workbook(string) constructor automatically detects the file format.
            Workbook workbook = new Workbook(filePath);

            // Output some basic information to confirm successful loading.
            Console.WriteLine($"Workbook loaded successfully from '{filePath}'.");
            Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");
            Console.WriteLine($"Contains macros: {workbook.HasMacro}");
        }
        catch (Exception ex)
        {
            // Catch any exceptions (e.g., corrupted file, unsupported format) and report them.
            Console.WriteLine($"Failed to load workbook. Exception: {ex.Message}");
        }
    }
}
