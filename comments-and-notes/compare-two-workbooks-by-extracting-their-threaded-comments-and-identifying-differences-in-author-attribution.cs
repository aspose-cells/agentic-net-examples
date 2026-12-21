// Title: C# code to compare threaded comment authors across two Excel workbooks with Aspose.Cells
// Common Searches: Aspose.Cells C# extract threaded comment authors from an Excel worksheet | compare author lists of threaded comments between two .xlsx files using .NET | detect differences in Excel cell comment authors with Aspose.Cells library | C# program to list and compare threaded comment authors in multiple workbooks | how to find mismatched comment authors in Excel workbooks using Aspose.Cells
// Tags: threaded comment author extraction Aspose.Cells .NET | compare Excel workbook comment authors C# | author attribution mismatch detection Aspose.Cells | cell address mapping threaded comments .NET | Excel .xlsx threaded comment comparison using Aspose

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace ThreadedCommentComparer
{
    // The example loads two Excel workbooks, iterates each worksheet to collect the authors of all threaded comments per cell, stores them in dictionaries keyed by sheet!cell address, and then compares the dictionaries to report any cells with differing author sets, including cases where comments exist only in one workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect exactly two arguments: paths to the workbooks to compare
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: ThreadedCommentComparer <WorkbookPath1> <WorkbookPath2>");
                return;
            }

            string path1 = args[0];
            string path2 = args[1];

            if (!File.Exists(path1))
            {
                Console.WriteLine($"Error: File not found - {path1}");
                return;
            }

            if (!File.Exists(path2))
            {
                Console.WriteLine($"Error: File not found - {path2}");
                return;
            }

            try
            {
                // Load the two workbooks
                Workbook wb1 = new Workbook(path1);
                Workbook wb2 = new Workbook(path2);

                // Extract threaded comment author information
                var map1 = ExtractThreadedCommentAuthors(wb1);
                var map2 = ExtractThreadedCommentAuthors(wb2);

                // Compare the two maps and output differences
                CompareCommentAuthors(map1, map2);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Dictionary<string, List<string>> ExtractThreadedCommentAuthors(Workbook workbook)
        {
            var result = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Iterate through all comments in the worksheet
                CommentCollection comments = sheet.Comments;
                for (int i = 0; i < comments.Count; i++)
                {
                    Comment comment = comments[i];

                    // Build the cell address (e.g., Sheet1!A1)
                    string cellAddress = $"{sheet.Name}!{sheet.Cells[comment.Row, comment.Column].Name}";

                    // Ensure the entry exists
                    if (!result.TryGetValue(cellAddress, out List<string> authors))
                    {
                        authors = new List<string>();
                        result[cellAddress] = authors;
                    }

                    // Retrieve threaded comments for this comment
                    ThreadedCommentCollection threadedComments = comment.ThreadedComments;
                    for (int j = 0; j < threadedComments.Count; j++)
                    {
                        ThreadedComment tComment = threadedComments[j];
                        string authorName = tComment.Author?.Name ?? "Unknown";
                        authors.Add(authorName);
                    }
                }
            }

            return result;
        }

        /// <summary>
        /// Compares two dictionaries of cell‑to‑author lists and prints differences in author attribution.
        /// </summary>
        private static void CompareCommentAuthors(
            Dictionary<string, List<string>> map1,
            Dictionary<string, List<string>> map2)
        {
            // Union of all cell keys from both workbooks
            var allKeys = new HashSet<string>(map1.Keys, StringComparer.OrdinalIgnoreCase);
            allKeys.UnionWith(map2.Keys);

            bool anyDifference = false;

            foreach (string key in allKeys.OrderBy(k => k))
            {
                map1.TryGetValue(key, out List<string> authors1);
                map2.TryGetValue(key, out List<string> authors2);

                authors1 = authors1 ?? new List<string>();
                authors2 = authors2 ?? new List<string>();

                // Sort the author lists for reliable comparison
                var sorted1 = authors1.OrderBy(a => a).ToList();
                var sorted2 = authors2.OrderBy(a => a).ToList();

                bool same = sorted1.SequenceEqual(sorted2, StringComparer.OrdinalIgnoreCase);

                if (!same)
                {
                    anyDifference = true;
                    Console.WriteLine($"Difference found in cell {key}:");

                    if (sorted1.Count == 0)
                    {
                        Console.WriteLine($"  - Present only in Workbook 2 with authors: {string.Join(", ", sorted2)}");
                    }
                    else if (sorted2.Count == 0)
                    {
                        Console.WriteLine($"  - Present only in Workbook 1 with authors: {string.Join(", ", sorted1)}");
                    }
                    else
                    {
                        // Show detailed mismatches
                        var onlyIn1 = sorted1.Except(sorted2, StringComparer.OrdinalIgnoreCase).ToList();
                        var onlyIn2 = sorted2.Except(sorted1, StringComparer.OrdinalIgnoreCase).ToList();

                        if (onlyIn1.Count > 0)
                        {
                            Console.WriteLine($"  - Authors only in Workbook 1: {string.Join(", ", onlyIn1)}");
                        }

                        if (onlyIn2.Count > 0)
                        {
                            Console.WriteLine($"  - Authors only in Workbook 2: {string.Join(", ", onlyIn2)}");
                        }
                    }

                    Console.WriteLine();
                }
            }

            if (!anyDifference)
            {
                Console.WriteLine("No differences in threaded comment author attribution were found between the two workbooks.");
            }
        }
    }
}
