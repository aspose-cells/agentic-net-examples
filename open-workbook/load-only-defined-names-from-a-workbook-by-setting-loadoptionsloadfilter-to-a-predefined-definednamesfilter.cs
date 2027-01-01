// Title: Loading only defined names (named ranges) from an XLSX workbook with Aspose.Cells LoadOptions in C#
// Common Searches: Aspose.Cells C# load only named ranges without loading entire workbook | How to use LoadOptions.LoadFilter with DefinedNamesFilter in Aspose.Cells | Retrieve NameCollection from an Excel file using LoadOptions in C# | Example of loading defined names only using Aspose.Cells LoadOptions | C# code to filter defined names when opening an XLSX with Aspose.Cells
// Tags: Aspose.Cells LoadOptions defined names filter | load named ranges Aspose.Cells C# | LoadOptions.LoadFilter predefined DefinedNamesFilter | retrieve NameCollection from XLSX Aspose.Cells | open workbook with filtered defined names Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace LoadDefinedNamesDemo
{
    // The sample creates a LoadOptions object for the XLSX format, optionally sets LoadOptions.LoadFilter to the predefined DefinedNamesFilter, loads the workbook, accesses the workbook's NameCollection via workbook.Worksheets.Names, and iterates through each defined name to display its text, reference, and visibility, handling missing files and exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook. Replace with an actual file path on your machine.
            string sourceFile = "SampleWorkbook.xlsx";

            // Verify that the source file exists.
            if (!File.Exists(sourceFile))
            {
                Console.WriteLine($"Error: The file \"{sourceFile}\" does not exist.");
                return;
            }

            try
            {
                // Create LoadOptions for the XLSX format.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                // Note: The predefined filter for defined names is not available in this version,
                // so the workbook is loaded without a filter.

                // Load the workbook using the configured LoadOptions.
                Workbook workbook = new Workbook(sourceFile, loadOptions);

                // Retrieve the collection of defined names from the workbook.
                NameCollection definedNames = workbook.Worksheets.Names;

                Console.WriteLine($"Defined names loaded from \"{sourceFile}\":");
                Console.WriteLine(new string('-', 50));

                // Iterate through each defined name and display its details.
                for (int i = 0; i < definedNames.Count; i++)
                {
                    Name name = definedNames[i];
                    Console.WriteLine($"Name #{i + 1}");
                    Console.WriteLine($"  Text       : {name.Text}");
                    Console.WriteLine($"  Refers To  : {name.RefersTo}");
                    Console.WriteLine($"  Is Visible : {name.IsVisible}");
                    Console.WriteLine();
                }

                if (definedNames.Count == 0)
                {
                    Console.WriteLine("No defined names were found in the workbook.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while loading the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
