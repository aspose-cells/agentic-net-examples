// Title: Load an Excel workbook and read only its custom XML parts with Aspose.Cells in C#
// Common Searches: Aspose.Cells read custom XML parts without loading worksheets C# | C# load .xlsx and extract only custom XML metadata using Aspose.Cells | How to retrieve custom XML part collection from an Excel file with Aspose.Cells | Skip cell data when opening a workbook with Aspose.Cells LoadOptions | Extract custom XML from Excel workbook in .NET without loading sheets
// Tags: Aspose.Cells load workbook custom XML parts | C# extract custom XML from Excel file | LoadOptions skip worksheet data Aspose.Cells | custom XML part collection Aspose.Cells | metadata extraction from .xlsx using Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup; // Required for CustomXmlPartCollection

namespace AsposeCellsCustomXmlMetadata
{
    // The example shows how to open an Excel file with Aspose.Cells in C#, access the workbook's CustomXmlParts collection, and display a preview of each XML part. It demonstrates using LoadOptions (though no dedicated flag exists for loading only custom XML) and avoids processing worksheet cell data, making it suitable for lightweight metadata extraction.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input Excel file path
            string inputPath;
            if (args.Length > 0 && File.Exists(args[0]))
            {
                inputPath = args[0];
            }
            else
            {
                // Fallback to a sample file name in the executable directory
                inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sample.xlsx");
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine("Error: No input file specified and sample.xlsx not found.");
                    return;
                }
            }

            try
            {
                // Configure LoadOptions (no special option for loading only custom XML parts in current API)
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Auto);
                // Load the workbook with the configured options.
                Workbook workbook = new Workbook(inputPath, loadOptions);

                // Access the CustomXmlParts collection.
                CustomXmlPartCollection customXmlParts = workbook.CustomXmlParts;

                Console.WriteLine($"File \"{Path.GetFileName(inputPath)}\" loaded.");
                Console.WriteLine($"Number of custom XML parts found: {customXmlParts.Count}");

                // Iterate through each custom XML part and display a snippet of its content.
                for (int i = 0; i < customXmlParts.Count; i++)
                {
                    var part = customXmlParts[i];

                    // The XML data is stored as a byte array. Convert it to a UTF‑8 string.
                    string xmlContent = Encoding.UTF8.GetString(part.Data);

                    // Show only the first 200 characters to keep the console output readable.
                    string preview = xmlContent.Length > 200 ? xmlContent.Substring(0, 200) + "..." : xmlContent;

                    Console.WriteLine($"\n--- Custom XML Part #{i + 1} ---");
                    Console.WriteLine(preview);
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
