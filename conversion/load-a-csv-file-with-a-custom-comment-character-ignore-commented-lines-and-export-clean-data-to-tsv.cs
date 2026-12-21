// Title: Load a CSV with a custom comment character, filter out comment lines, and export to TSV using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# ignore lines starting with # when loading CSV | filter comment rows from CSV before converting to TSV in .NET | load CSV with custom comment delimiter using TxtLoadOptions Aspose.Cells | export filtered CSV data to TSV with Aspose.Cells C# | remove # comment lines from CSV file and save as tab‑separated values
// Tags: Aspose.Cells CSV comment line filtering | TxtLoadOptions custom comment character | CSV to TSV conversion Aspose.Cells | C# remove commented rows from CSV | TxtSaveOptions TSV export

using System;
using System.IO;
using Aspose.Cells;

// The example creates a CSV containing lines that begin with '#', removes those comment lines, loads the cleaned data into an Aspose.Cells Workbook using TxtLoadOptions, and then saves the workbook as a tab‑separated values (TSV) file with TxtSaveOptions.
class Program
{
    static void Main(string[] args)
    {
        const string inputCsv = "input.csv";
        const string filteredCsv = "filtered.csv";
        const string outputTsv = "output.tsv";

        // -----------------------------------------------------------------
        // Step 1: Create a sample CSV file that contains comment lines.
        // -----------------------------------------------------------------
        try
        {
            string[] sampleLines = new[]
            {
                "# This is a comment line and should be ignored",
                "Name,Age,Country",
                "Alice,30,USA",
                "# Another comment that must be skipped",
                "Bob,25,Canada",
                "Charlie,35,UK"
            };
            File.WriteAllLines(inputCsv, sampleLines);
            Console.WriteLine($"Sample CSV file '{inputCsv}' created.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to create sample CSV file: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // Step 2: Remove comment lines before loading.
        // -----------------------------------------------------------------
        try
        {
            if (!File.Exists(inputCsv))
            {
                Console.WriteLine($"Input CSV file '{inputCsv}' not found.");
                return;
            }

            var filteredLines = new System.Collections.Generic.List<string>();
            foreach (var line in File.ReadAllLines(inputCsv))
            {
                if (!line.StartsWith("#"))
                {
                    filteredLines.Add(line);
                }
            }
            File.WriteAllLines(filteredCsv, filteredLines);
            Console.WriteLine($"Comment lines removed. Filtered file '{filteredCsv}' created.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error filtering comment lines: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // Step 3: Load the filtered CSV file.
        // -----------------------------------------------------------------
        Workbook workbook;
        try
        {
            TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
            {
                Separator = ',',
                SeparatorString = ",",
                HasTextQualifier = true,
                TextQualifier = '\"'
            };

            workbook = new Workbook(filteredCsv, loadOptions);
            Console.WriteLine("Filtered CSV file loaded successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading CSV file: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // Step 4: Save the workbook as a TSV (tab‑separated values) file.
        // -----------------------------------------------------------------
        try
        {
            TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Tsv)
            {
                Separator = '\t',
                SeparatorString = "\t",
                QuoteType = TxtValueQuoteType.Normal // values quoted only when necessary
            };

            workbook.Save(outputTsv, saveOptions);
            Console.WriteLine($"Workbook saved as TSV to '{outputTsv}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving TSV file: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // Step 5: Verify the output (optional)
        // -----------------------------------------------------------------
        try
        {
            Console.WriteLine("\n--- Content of generated TSV file ---");
            Console.WriteLine(File.ReadAllText(outputTsv));
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unable to read TSV file for verification: {ex.Message}");
        }
        finally
        {
            // Clean up temporary filtered file
            if (File.Exists(filteredCsv))
            {
                try { File.Delete(filteredCsv); } catch { /* ignore */ }
            }
        }
    }
}
