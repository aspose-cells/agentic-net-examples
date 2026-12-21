// Title: Export all worksheet formulas to a single LaTeX file using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export formulas from each worksheet to one LaTeX document | How to generate LaTeX file with formulas from multiple Excel sheets using Aspose.Cells | Convert Excel cell formulas to LaTeX syntax with Aspose.Cells .NET | Combine formulas of all worksheets into a single LaTeX report in C# | Escape special characters when writing Excel formulas to LaTeX with Aspose.Cells
// Tags: Aspose.Cells formula extraction to LaTeX | C# generate LaTeX from Excel formulas | merge worksheet formulas into one LaTeX file | LaTeX character escaping for Excel data | batch export of formulas using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExportFormulasToLaTeX
{
    // The C# program validates input arguments, loads an Excel workbook with Aspose.Cells, iterates through every worksheet, extracts cells that contain formulas, converts each formula to a basic LaTeX representation by stripping the leading '=', applying simple operator replacements and escaping LaTeX‑special characters, and writes the results into a single LaTeX document with sections for each worksheet.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: ExportFormulasToLaTeX <inputWorkbookPath> <outputLaTeXPath>");
                return;
            }

            string workbookPath = args[0];
            string outputLaTeXPath = args[1];

            // Verify that the input workbook exists
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The workbook file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Prepare a StringWriter to accumulate LaTeX content
                using (StringWriter latexWriter = new StringWriter())
                {
                    // Write a basic LaTeX document header
                    latexWriter.WriteLine(@"\documentclass{article}");
                    latexWriter.WriteLine(@"\usepackage{amsmath}");
                    latexWriter.WriteLine(@"\begin{document}");
                    latexWriter.WriteLine(@"\section*{Exported Formulas}");

                    // Iterate through each worksheet
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        // Add a subsection for the current worksheet
                        latexWriter.WriteLine($@"\subsection*{{Worksheet: {EscapeLaTeX(sheet.Name)}}}");

                        // Flag to indicate whether any formulas were found in this sheet
                        bool sheetHasFormulas = false;

                        // Iterate through all used cells in the worksheet
                        Cells cells = sheet.Cells;
                        int maxRow = cells.MaxDataRow;
                        int maxColumn = cells.MaxDataColumn;

                        for (int row = 0; row <= maxRow; row++)
                        {
                            for (int col = 0; col <= maxColumn; col++)
                            {
                                Cell cell = cells[row, col];
                                if (!string.IsNullOrEmpty(cell.Formula) && cell.IsFormula)
                                {
                                    sheetHasFormulas = true;
                                    string cellAddress = cell.Name; // e.g., "B2"
                                    string formula = cell.Formula;   // e.g., "=SUM(A1:A10)"

                                    // Convert the Excel formula to a LaTeX‑compatible representation.
                                    // Aspose.Cells does not provide a direct formula‑to‑LaTeX conversion,
                                    // so we perform a simple transformation:
                                    //   1. Remove the leading '='.
                                    //   2. Escape LaTeX special characters.
                                    //   3. Wrap the result in math delimiters.
                                    string latexFormula = ConvertFormulaToLaTeX(formula);

                                    latexWriter.WriteLine($@"\textbf{{{EscapeLaTeX(cellAddress)}}}: ${latexFormula}$\\");
                                }
                            }
                        }

                        if (!sheetHasFormulas)
                        {
                            latexWriter.WriteLine(@"\emph{No formulas found in this worksheet.}\\");
                        }
                    }

                    // End of document
                    latexWriter.WriteLine(@"\end{document}");

                    // Write the accumulated LaTeX content to the output file
                    File.WriteAllText(outputLaTeXPath, latexWriter.ToString());
                }

                Console.WriteLine($"LaTeX document successfully created at \"{outputLaTeXPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Converts an Excel formula string to a LaTeX‑compatible expression.
        /// This method performs a minimal conversion:
        /// - Strips the leading '=' character.
        /// - Replaces common Excel operators with LaTeX equivalents.
        /// - Escapes LaTeX special characters.
        /// </summary>
        private static string ConvertFormulaToLaTeX(string excelFormula)
        {
            if (string.IsNullOrEmpty(excelFormula))
                return string.Empty;

            // Remove leading '=' if present
            string formula = excelFormula.StartsWith("=") ? excelFormula.Substring(1) : excelFormula;

            // Basic replacements (extend as needed)
            formula = formula.Replace("^", @"\hat{}"); // exponentiation placeholder
            formula = formula.Replace("*", @"\times ");
            formula = formula.Replace("/", @"\div ");
            formula = formula.Replace("<>", @"\neq ");
            formula = formula.Replace("<=", @"\leq ");
            formula = formula.Replace(">=", @"\geq ");

            // Escape LaTeX special characters
            formula = EscapeLaTeX(formula);

            return formula;
        }

        /// <summary>
        /// Escapes characters that have special meaning in LaTeX.
        /// </summary>
        private static string EscapeLaTeX(string input)
        {
            if (string.IsNullOrEmpty(input))
                return string.Empty;

            return input
                .Replace(@"\", @"\textbackslash{}")
                .Replace("{", @"\{")
                .Replace("}", @"\}")
                .Replace("#", @"\#")
                .Replace("$", @"\$")
                .Replace("%", @"\%")
                .Replace("&", @"\&")
                .Replace("_", @"\_")
                .Replace("^", @"\^{}")
                .Replace("~", @"\~{}");
        }
    }
}
