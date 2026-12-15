// Title: Extract OData.Feed service URLs from an Excel workbook's DataMashup using Aspose.Cells for .NET
// Common Searches: C# read Power Query OData.Feed connection string from Excel with Aspose.Cells | how to list OData service URLs defined in workbook DataMashup via Aspose.Cells | parse OData.Feed URLs from Power Query formulas using Aspose.Cells .NET | retrieve OData connection details from an Excel file programmatically in C# | Aspose.Cells example to extract OData.Feed endpoint from DataMashup object
// Tags: Aspose.Cells DataMashup OData.Feed extraction | C# parse Power Query formulas for OData URLs | Excel workbook OData connection retrieval using Aspose.Cells | regular expression OData.Feed URL parsing in C# | log OData service endpoint from workbook DataMashup

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.QueryTables;

namespace ODataConnectionExtractor
{
    // The sample loads an Excel workbook with Aspose.Cells, accesses its DataMashup, iterates through Power Query formulas, and uses a regular expression to capture the URL argument of any OData.Feed calls. It prints each formula name and the discovered service endpoint, handling missing data and errors gracefully.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ODataConnectionExtractor.exe <excelFilePath>");
                return;
            }

            string filePath = args[0];

            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: File not found - {filePath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(filePath);

                // Access the DataMashup object
                DataMashup mashup = workbook.DataMashup;
                if (mashup == null)
                {
                    Console.WriteLine("The workbook does not contain any DataMashup information.");
                    return;
                }

                // Retrieve all Power Query formulas
                PowerQueryFormulaCollection formulas = mashup.PowerQueryFormulas;
                if (formulas == null || formulas.Count == 0)
                {
                    Console.WriteLine("No Power Query formulas were found in the workbook.");
                    return;
                }

                bool anyODataFound = false;

                // Regular expression to capture the first string literal argument of OData.Feed(...)
                // Example formula fragment: OData.Feed("https://services.odata.org/V4/Northwind/Northwind.svc/")
                Regex odataRegex = new Regex(@"OData\.Feed\s*\(\s*""([^""]+)""", RegexOptions.IgnoreCase);

                foreach (PowerQueryFormula formula in formulas)
                {
                    string definition = formula.FormulaDefinition;
                    if (string.IsNullOrEmpty(definition))
                        continue;

                    // Look for the OData.Feed function call
                    if (definition.IndexOf("OData.Feed", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        Match match = odataRegex.Match(definition);
                        if (match.Success)
                        {
                            string url = match.Groups[1].Value;
                            Console.WriteLine($"OData connection found:");
                            Console.WriteLine($"  Formula Name : {formula.Name}");
                            Console.WriteLine($"  Service URL  : {url}");
                            anyODataFound = true;
                        }
                        else
                        {
                            Console.WriteLine($"OData.Feed detected in formula '{formula.Name}' but the URL could not be parsed.");
                            anyODataFound = true; // Considered found even if parsing failed
                        }
                    }
                }

                if (!anyODataFound)
                {
                    Console.WriteLine("No OData.Feed connections were detected in the workbook.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }
    }
}
