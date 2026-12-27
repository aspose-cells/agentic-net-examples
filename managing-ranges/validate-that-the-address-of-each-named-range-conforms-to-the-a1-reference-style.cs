using System;
using System.IO;
using Aspose.Cells;

namespace ValidateNamedRangesA1Style
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expects the first command‑line argument to be the path of the Excel file to validate.
        /// If no argument is supplied, the program will attempt to open "Sample.xlsx" in the current directory.
        /// </summary>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Load the workbook
            // -----------------------------------------------------------------
            string workbookPath = args.Length > 0 ? args[0] : "Sample.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File \"{workbookPath}\" does not exist.");
                return;
            }

            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{workbookPath}\": {ex.Message}");
                return;
            }

            Console.WriteLine($"Workbook \"{workbookPath}\" loaded successfully.");
            Console.WriteLine();

            // -----------------------------------------------------------------
            // 2. Validate all named ranges defined in the workbook
            // -----------------------------------------------------------------
            bool anyInvalid = false;

            // The NameCollection returned by Worksheets.Names contains both workbook‑level
            // and worksheet‑level named ranges.
            ValidateNameCollection(workbook.Worksheets.Names, "<workbook>", ref anyInvalid);

            // -----------------------------------------------------------------
            // 3. Summary
            // -----------------------------------------------------------------
            Console.WriteLine();
            if (anyInvalid)
            {
                Console.WriteLine("Validation completed: SOME named ranges do NOT conform to A1 reference style.");
            }
            else
            {
                Console.WriteLine("Validation completed: ALL named ranges conform to A1 reference style.");
            }
        }

        /// <summary>
        /// Validates every <see cref="Name"/> in the supplied collection.
        /// </summary>
        /// <param name="names">The collection of named ranges.</param>
        /// <param name="scope">A textual description of the scope (e.g., "<workbook>").</param>
        /// <param name="anyInvalid">Reference flag that becomes true if any invalid address is found.</param>
        private static void ValidateNameCollection(NameCollection names, string scope, ref bool anyInvalid)
        {
            if (names == null || names.Count == 0)
                return;

            int index = 0;
            foreach (Name namedRange in names)
            {
                // Use a generated placeholder name if the Name object does not expose its identifier.
                string placeholderName = $"Name_{index++}";

                string refersTo = namedRange.RefersTo; // Example: =Sheet1!$A$1:$B$2  or =R1C1 style
                if (string.IsNullOrEmpty(refersTo))
                {
                    Console.WriteLine($"[WARN] Named range \"{placeholderName}\" in {scope} has an empty RefersTo.");
                    anyInvalid = true;
                    continue;
                }

                // Remove leading '=' if present
                if (refersTo.StartsWith("="))
                    refersTo = refersTo.Substring(1);

                // Strip sheet qualifier if present (e.g., Sheet1!$A$1)
                string addressPart = refersTo;
                int exclPos = refersTo.IndexOf('!');
                if (exclPos >= 0 && exclPos < refersTo.Length - 1)
                {
                    addressPart = refersTo.Substring(exclPos + 1);
                }

                // A range may be a single cell or a multi‑cell range separated by ':'
                string[] addressTokens = addressPart.Split(':');

                bool isValid = true;
                foreach (string token in addressTokens)
                {
                    string trimmed = token.Trim();

                    // Quick reject patterns that are clearly R1C1 style
                    if (IsR1C1Style(trimmed))
                    {
                        isValid = false;
                        break;
                    }

                    // Use CellsHelper to attempt conversion; it throws on invalid A1 addresses.
                    try
                    {
                        int row, column;
                        CellsHelper.CellNameToIndex(trimmed, out row, out column);
                    }
                    catch
                    {
                        isValid = false;
                        break;
                    }
                }

                if (isValid)
                {
                    Console.WriteLine($"[OK]   Named range \"{placeholderName}\" in {scope} -> \"{namedRange.RefersTo}\" is A1 style.");
                }
                else
                {
                    Console.WriteLine($"[FAIL] Named range \"{placeholderName}\" in {scope} -> \"{namedRange.RefersTo}\" is NOT A1 style.");
                    anyInvalid = true;
                }
            }
        }

        /// <summary>
        /// Very simple heuristic to detect R1C1 style references.
        /// Returns true if the token contains patterns like R1C1, R[1]C[2], etc.
        /// </summary>
        private static bool IsR1C1Style(string token)
        {
            // Upper‑case for comparison
            string upper = token.ToUpperInvariant();

            // Look for 'R' followed by a digit or '[' and later a 'C'
            if (upper.StartsWith("R"))
            {
                int cPos = upper.IndexOf('C', 1);
                if (cPos > 1)
                {
                    string between = upper.Substring(1, cPos - 1);
                    if (!string.IsNullOrWhiteSpace(between))
                        return true;
                }
            }

            return false;
        }
    }
}