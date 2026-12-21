// Title: Export dependent cells of an Excel formula to a CSV file using Aspose.Cells for .NET
// Common Searches: how to get precedent cells of a formula with Aspose.Cells C# and save to CSV | C# code to list all cells referenced by a formula and export to UTF-8 CSV using Aspose.Cells | export Excel formula dependencies to CSV file with Aspose.Cells .NET library | retrieve external link references from a formula and write to CSV using Aspose.Cells | Aspose.Cells GetPrecedents example for exporting dependent cell addresses to CSV
// Tags: Aspose.Cells GetPrecedents API usage | write dependent cells to CSV with C# | process ReferredAreaCollection for formula precedents | export external link references from Excel formula | CSV escaping for Excel cell values in .NET

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

// The sample loads an Excel workbook with Aspose.Cells, locates a cell containing a formula, obtains its precedent cells via GetPrecedents, iterates each ReferredArea (including external links), extracts sheet name, address, and value, applies proper CSV escaping, and writes the data to a UTF-8 CSV file with a header row.
class Program
{
    private static string EscapeCsv(string field)
    {
        if (field == null)
            return "";

        bool mustQuote = field.Contains(",") || field.Contains("\"") || field.Contains("\r") || field.Contains("\n");
        if (mustQuote)
        {
            var sb = new StringBuilder();
            sb.Append('\"');
            foreach (char c in field)
            {
                if (c == '\"')
                    sb.Append("\"\"");
                else
                    sb.Append(c);
            }
            sb.Append('\"');
            return sb.ToString();
        }
        return field;
    }

    /// <summary>
    /// Exports the cells referenced by a formula (its precedents) to a CSV file.
    /// </summary>
    /// <param name="excelPath">Path to the source workbook.</param>
    /// <param name="cellAddress">Address of the cell that contains the formula (e.g., C1).</param>
    /// <param name="csvPath">Path where the CSV file will be written.</param>
    private static void ExportFormulaDependents(string excelPath, string cellAddress, string csvPath)
    {
        // Load the workbook
        Workbook workbook = new Workbook(excelPath);

        // Use the first worksheet (you can adapt this to select by name/index)
        Worksheet worksheet = workbook.Worksheets[0];

        // Retrieve the cell that holds the formula
        Cell formulaCell = worksheet.Cells[cellAddress];
        if (formulaCell == null)
        {
            Console.WriteLine($"Cell {cellAddress} not found in the first worksheet.");
            return;
        }

        // Ensure the cell actually contains a formula
        if (string.IsNullOrEmpty(formulaCell.Formula))
        {
            Console.WriteLine($"Cell {cellAddress} does not contain a formula.");
            return;
        }

        // Get the collection of referred areas (precedents)
        ReferredAreaCollection referredAreas = formulaCell.GetPrecedents();

        using (var writer = new StreamWriter(csvPath, false, Encoding.UTF8))
        {
            // Write CSV header
            writer.WriteLine("SheetName,Address,Value,ExternalFile");

            if (referredAreas == null || referredAreas.Count == 0)
            {
                Console.WriteLine($"Formula in {cellAddress} does not reference any other cells.");
                return;
            }

            foreach (ReferredArea area in referredAreas)
            {
                // Determine the sheet that contains the area
                string sheetName = area.SheetName;
                Worksheet targetSheet = workbook.Worksheets[sheetName];

                // If the area is an external link we cannot resolve values from the current workbook
                string externalFile = area.IsExternalLink ? area.ExternalFileName : "";

                // Iterate over each cell in the area
                for (int row = area.StartRow; row <= area.EndRow; row++)
                {
                    for (int col = area.StartColumn; col <= area.EndColumn; col++)
                    {
                        string address = CellsHelper.CellIndexToName(row, col);
                        string value = "";

                        if (!area.IsExternalLink && targetSheet != null)
                        {
                            object rawValue = targetSheet.Cells[row, col].Value;
                            value = rawValue?.ToString() ?? "";
                        }

                        // Write a CSV line
                        writer.WriteLine($"{EscapeCsv(sheetName)},{EscapeCsv(address)},{EscapeCsv(value)},{EscapeCsv(externalFile)}");
                    }
                }
            }
        }

        Console.WriteLine($"Dependent cells exported successfully to \"{csvPath}\".");
    }

    static void Main(string[] args)
    {
        // Expected arguments:
        // 1. Path to the Excel file
        // 2. Cell address containing the formula (e.g., C1)
        // 3. Output CSV file path
        if (args.Length != 3)
        {
            Console.WriteLine("Usage: Program.exe <ExcelFilePath> <FormulaCellAddress> <OutputCsvPath>");
            return;
        }

        string excelPath = args[0];
        string formulaCellAddress = args[1];
        string csvPath = args[2];

        if (!File.Exists(excelPath))
        {
            Console.WriteLine($"Error: Excel file \"{excelPath}\" does not exist.");
            return;
        }

        try
        {
            ExportFormulaDependents(excelPath, formulaCellAddress, csvPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
