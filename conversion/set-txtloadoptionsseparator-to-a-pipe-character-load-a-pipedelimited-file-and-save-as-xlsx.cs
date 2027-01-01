// Title: Import a pipe‑delimited text file using TxtLoadOptions.Separator and save it as XLSX with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells load pipe delimited txt file with custom separator | How to set TxtLoadOptions.Separator to '|' for text import in Aspose.Cells | Convert pipe separated values to Excel workbook using Aspose.Cells .NET | Saving a workbook loaded from a pipe‑delimited file as XLSX with Aspose.Cells | Aspose.Cells TxtLoadOptions example for importing pipe‑delimited data
// Tags: TxtLoadOptions custom pipe separator | Aspose.Cells import pipe delimited data | save workbook to XLSX Aspose.Cells | convert pipe separated values to Excel format | Aspose.Cells text import with custom delimiter

using System;
using System.IO;
using Aspose.Cells;

// The example creates a temporary pipe‑delimited text file, configures TxtLoadOptions.Separator to the '|' character, loads the file into an Aspose.Cells Workbook, saves the workbook as an XLSX file, and then cleans up the temporary file.
class Program
{
    static void Main()
    {
        // Define a temporary pipe‑delimited file path
        string tempFilePath = Path.Combine(Path.GetTempPath(), "sample_pipe_delimited.txt");

        // Sample pipe‑delimited content
        string[] sampleLines = new string[]
        {
            "Name|Age|City",
            "John Doe|30|New York",
            "Jane Smith|25|Los Angeles",
            "Bob Johnson|40|Chicago"
        };

        // Write the sample data to the temporary file
        try
        {
            File.WriteAllLines(tempFilePath, sampleLines);
            Console.WriteLine($"Pipe‑delimited file created at: {tempFilePath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to create sample file: {ex.Message}");
            return;
        }

        // Configure TxtLoadOptions to use the pipe character as separator
        TxtLoadOptions loadOptions = new TxtLoadOptions();
        loadOptions.Separator = '|';

        // Load the pipe‑delimited file into a Workbook
        Workbook workbook;
        try
        {
            workbook = new Workbook(tempFilePath, loadOptions);
            Console.WriteLine("File loaded successfully into workbook.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading pipe‑delimited file: {ex.Message}");
            return;
        }

        // Define the output XLSX path (saved in the current directory)
        string outputXlsxPath = Path.Combine(Environment.CurrentDirectory, "output.xlsx");

        // Save the workbook as XLSX
        try
        {
            workbook.Save(outputXlsxPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved as XLSX to: {outputXlsxPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook as XLSX: {ex.Message}");
        }

        // Optional: clean up the temporary file
        try
        {
            if (File.Exists(tempFilePath))
            {
                File.Delete(tempFilePath);
                Console.WriteLine("Temporary pipe‑delimited file deleted.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to delete temporary file: {ex.Message}");
        }
    }
}
