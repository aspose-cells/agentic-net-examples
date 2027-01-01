using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        try
        {
            // Ensure the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
                throw new FileNotFoundException($"The input file '{inputPath}' was not found.");

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            bool hasExternalHyperlink = false;

            // Scan all worksheets for hyperlinks (treated as external for this example)
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                HyperlinkCollection hyperlinks = sheet.Hyperlinks;

                foreach (Hyperlink link in hyperlinks)
                {
                    // If any hyperlink exists, consider it external for the purpose of this demo
                    hasExternalHyperlink = true;
                    break;
                }

                if (hasExternalHyperlink)
                    break;
            }

            // If the LinksUpToDate property is available, set it; otherwise, skip.
            // This property may not exist in older Aspose.Cells versions.
            var settings = workbook.Settings;
            var propInfo = typeof(WorkbookSettings).GetProperty("LinksUpToDate");
            if (propInfo != null && propInfo.CanWrite)
            {
                propInfo.SetValue(settings, hasExternalHyperlink);
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}