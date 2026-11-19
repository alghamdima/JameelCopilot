using System.IO;
using System.Linq;

namespace JameelCopilot.Tests.Helpers
{
    /// <summary>Finds a repository file by walking up from the test output folder.</summary>
    internal static class RepoFiles
    {
        public static string Find(params string[] parts)
        {
            var relative = Path.Combine(parts);
            for (var dir = new DirectoryInfo(Directory.GetCurrentDirectory()); dir != null; dir = dir.Parent)
            {
                var candidate = Path.Combine(dir.FullName, relative);
                if (File.Exists(candidate)) return candidate;
            }
            throw new FileNotFoundException("Could not find " + relative + " above " + Directory.GetCurrentDirectory());
        }

        /// <summary>
        /// The whole text of a partial class: the named file and its "Name.*.cs"
        /// parts beside it, so a check on the class cannot miss a part.
        /// </summary>
        public static string ReadPartialClass(params string[] parts)
        {
            var main = Find(parts);
            if (PartsBeside(main).Count == 0) throw new FileNotFoundException("No partial files beside " + main);
            return ReadWithParts(parts);
        }

        /// <summary>
        /// A source file with its "Name.*.cs" parts, if it has any: a guard on a class reads every part,
        /// so code moved into a part is not missed. The main file comes first.
        /// </summary>
        public static string ReadWithParts(params string[] parts)
        {
            var main = Find(parts);
            return string.Concat(new[] { main }.Concat(PartsBeside(main)).Select(File.ReadAllText));
        }

        private static System.Collections.Generic.List<string> PartsBeside(string main) =>
            Directory.GetFiles(Path.GetDirectoryName(main), Path.GetFileNameWithoutExtension(main) + ".*.cs")
                .Where(f => f.EndsWith(".cs", System.StringComparison.OrdinalIgnoreCase)).OrderBy(f => f, System.StringComparer.Ordinal).ToList();
    }
}
