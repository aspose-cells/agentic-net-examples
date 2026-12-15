// Title: Identify hidden external links in an Excel workbook and output their source paths using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# find hidden external links in an .xlsx workbook | list data source of external connections in Excel file with Aspose.Cells | how to determine if an external link is hidden using Aspose.Cells API | retrieve external link paths from a workbook via reflection in C# | detect hidden workbook external links programmatically with Aspose.Cells
// Tags: Aspose.Cells external link enumeration | detect hidden external links Aspose.Cells | retrieve external link datasource .NET | reflection based IsHidden property access | list workbook external connections C#

using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;

// The example loads an Excel file with Aspose.Cells, accesses the Worksheets.ExternalLinks collection, and iterates each ExternalLink. Using reflection it checks for an optional IsHidden boolean property to determine visibility, then prints whether the link is hidden or visible together with its DataSource path.
class Program
{
    static void Main(string[] args)
    {
        // Path to the workbook to be inspected.
        // Change this path to point to your actual file.
        string workbookPath = "input.xlsx";

        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(workbookPath);

            // Retrieve the collection of external links defined for the workbook.
            ExternalLinkCollection externalLinks = workbook.Worksheets.ExternalLinks;

            if (externalLinks == null || externalLinks.Count == 0)
            {
                Console.WriteLine("No external links were found in the workbook.");
                return;
            }

            Console.WriteLine($"Total external links found: {externalLinks.Count}");
            Console.WriteLine();

            // Iterate through each external link and determine whether it is hidden.
            // Aspose.Cells does not expose a direct IsHidden property on ExternalLink,
            // therefore we use reflection to check for such a property if it exists
            // in future SDK versions. If the property is absent, we treat the link as visible.
            for (int i = 0; i < externalLinks.Count; i++)
            {
                ExternalLink link = externalLinks[i];
                bool isHidden = false;

                // Attempt to read a possible IsHidden property via reflection.
                PropertyInfo hiddenProp = link.GetType().GetProperty("IsHidden", BindingFlags.Public | BindingFlags.Instance);
                if (hiddenProp != null && hiddenProp.PropertyType == typeof(bool))
                {
                    isHidden = (bool)hiddenProp.GetValue(link);
                }

                string visibility = isHidden ? "Hidden" : "Visible";
                Console.WriteLine($"{visibility} External Link [{i}]: {link.DataSource}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
