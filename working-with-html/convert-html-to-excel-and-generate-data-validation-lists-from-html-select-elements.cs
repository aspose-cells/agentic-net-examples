// Title: Convert an HTML file to Excel and create data‑validation dropdowns from <select> elements using Aspose.Cells for .NET
// Common Searches: c# convert html page to xlsx with Aspose.Cells preserving select dropdowns | how to add Excel data validation list from html select options using Aspose.Cells | parse <select> tags in C# and generate in‑cell dropdowns in a workbook | Aspose.Cells load html and create validation columns for each select element | extract option values from html select and set validation list in Aspose.Cells
// Tags: Aspose.Cells HTML to XLSX conversion | data validation list from HTML select Aspose.Cells | extract select options C# regex | add in‑cell dropdown column Aspose.Cells | LoadOptions LoadFormat.Html Aspose.Cells

using System;
using System.IO;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace HtmlToExcelWithValidation
{
    // Simple DTO to hold information about a <select> element
    // The example reads an HTML file, extracts all <select> elements and their option values, loads the HTML into an Aspose.Cells workbook, then adds a separate column for each select with an in‑cell dropdown list based on the extracted options, and finally saves the result as an .xlsx file.
    public class SelectInfo
    {
        // Identifier of the select (id, name or generated)
        public string Identifier { get; set; } = string.Empty;
        public List<string> Options { get; set; } = new List<string>();
    }

    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Determine input HTML file and output Excel file paths
            // ------------------------------------------------------------
            string inputHtmlPath = args.Length > 0 ? args[0] : "input.html";
            string outputExcelPath = args.Length > 1 ? args[1] : "output.xlsx";

            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: HTML file not found at '{inputHtmlPath}'.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 2. Parse the HTML file for <select> elements
                // ------------------------------------------------------------
                List<SelectInfo> selects = ExtractSelectElements(inputHtmlPath);
                Console.WriteLine($"Found {selects.Count} <select> element(s) in the HTML.");

                // ------------------------------------------------------------
                // 3. Load the HTML into an Aspose.Cells workbook (converts tables)
                // ------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: No worksheets were created from the HTML.");
                    return;
                }

                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // 4. Insert validation lists derived from <select> elements
                // ------------------------------------------------------------
                // We'll place each validation list in a separate column after existing data.
                int startColumn = cells.MaxColumn + 1;
                int headerRow = 0; // Row 0 (first row) will hold the header (identifier)

                for (int i = 0; i < selects.Count; i++)
                {
                    SelectInfo sel = selects[i];
                    int colIndex = startColumn + i;

                    // Write header (identifier) so the user knows what the dropdown is for
                    cells[headerRow, colIndex].PutValue(string.IsNullOrEmpty(sel.Identifier) ? $"Select_{i + 1}" : sel.Identifier);

                    // Prepare the comma‑separated list required by Aspose.Cells validation
                    string listFormula = "\"" + string.Join(",", EscapeOptions(sel.Options)) + "\"";

                    // Define the range for the validation (rows 2‑100)
                    int firstDataRow = headerRow + 1;
                    int lastDataRow = firstDataRow + 98; // rows 2‑100 inclusive
                    CellArea area = new CellArea
                    {
                        StartRow = firstDataRow,
                        StartColumn = colIndex,
                        EndRow = lastDataRow,
                        EndColumn = colIndex
                    };

                    // Add validation for the defined area
                    int validationIndex = sheet.Validations.Add(area);
                    Validation validation = sheet.Validations[validationIndex];
                    validation.Type = ValidationType.List;
                    validation.Operator = OperatorType.None;
                    validation.Formula1 = listFormula;
                    validation.InCellDropDown = true;
                    validation.ShowError = true;
                    validation.ErrorTitle = "Invalid selection";
                    validation.ErrorMessage = $"Please select a value from the list for '{sel.Identifier}'.";

                    Console.WriteLine($"Added validation list to column {colIndex} with {sel.Options.Count} option(s).");
                }

                // ------------------------------------------------------------
                // 5. Save the resulting workbook
                // ------------------------------------------------------------
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputExcelPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputExcelPath);
                Console.WriteLine($"Excel file saved successfully to '{outputExcelPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="htmlPath">Full path to the HTML file.</param>
        /// <returns>List of SelectInfo objects.</returns>
        private static List<SelectInfo> ExtractSelectElements(string htmlPath)
        {
            var result = new List<SelectInfo>();
            string htmlContent = File.ReadAllText(htmlPath);

            // Regex to match <select ...>...</select>
            var selectRegex = new Regex(@"<select\b([^>]*)>(.*?)</select>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
            var matches = selectRegex.Matches(htmlContent);
            int unnamedCounter = 1;

            foreach (Match match in matches)
            {
                var info = new SelectInfo();

                // Extract attributes from the opening <select> tag
                string attrPart = match.Groups[1].Value;
                string id = GetAttributeValue(attrPart, "id");
                string name = GetAttributeValue(attrPart, "name");
                info.Identifier = !string.IsNullOrEmpty(id) ? id :
                                   !string.IsNullOrEmpty(name) ? name :
                                   $"Select_{unnamedCounter++}";

                // Extract <option> elements within the select
                string innerHtml = match.Groups[2].Value;
                var optionRegex = new Regex(@"<option\b([^>]*)>(.*?)</option>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
                var optionMatches = optionRegex.Matches(innerHtml);

                foreach (Match optMatch in optionMatches)
                {
                    string optAttr = optMatch.Groups[1].Value;
                    string optText = optMatch.Groups[2].Value.Trim();

                    string value = GetAttributeValue(optAttr, "value");
                    if (string.IsNullOrEmpty(value))
                        value = optText;

                    if (!string.IsNullOrEmpty(value))
                        info.Options.Add(value);
                }

                if (info.Options.Count > 0)
                    result.Add(info);
            }

            return result;
        }

        // Helper to extract attribute values from a tag attribute string
        private static string GetAttributeValue(string attributes, string attributeName)
        {
            var attrRegex = new Regex($@"{attributeName}\s*=\s*[""']([^""']*)[""']", RegexOptions.IgnoreCase);
            var match = attrRegex.Match(attributes);
            return match.Success ? match.Groups[1].Value : string.Empty;
        }

        private static IEnumerable<string> EscapeOptions(IEnumerable<string> options)
        {
            foreach (var opt in options)
            {
                if (opt.Contains(","))
                {
                    // Escape double quotes inside the option and wrap the whole thing in quotes
                    string escaped = opt.Replace("\"", "\"\"");
                    yield return $"\"{escaped}\"";
                }
                else
                {
                    yield return opt;
                }
            }
        }
    }
}
