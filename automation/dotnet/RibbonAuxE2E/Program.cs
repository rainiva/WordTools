using System;
using System.Collections.Generic;
using System.IO;

namespace RibbonAuxE2E
{
    internal static class Program
    {
        private static int Main(string[] args)
        {
            var options = ParseArgs(args);
            if (options == null)
            {
                Console.Error.WriteLine("Usage: RibbonAuxE2E -CaseId AC-R01 -RepoRoot <path> [-Visible false]");
                return 2;
            }

            var payload = new Dictionary<string, object>
            {
                ["case_id"] = options.CaseId,
                ["pass"] = false,
            };

            int exitCode;
            switch (options.CaseId.ToUpperInvariant())
            {
                case "AC-R01":
                    exitCode = R01LoggingRunner.Run(options, payload);
                    break;
                case "AC-R02":
                    exitCode = R02AboutRunner.Run(options, payload);
                    break;
                default:
                    payload["error"] = "Unsupported case: " + options.CaseId;
                    exitCode = 2;
                    break;
            }

            Console.WriteLine(SimpleJson.Serialize(payload));
            return exitCode;
        }

        private static Options ParseArgs(string[] args)
        {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            for (var i = 0; i < args.Length; i++)
            {
                var key = args[i].TrimStart('-');
                if (i + 1 < args.Length && !args[i + 1].StartsWith("-"))
                {
                    map[key] = args[++i];
                }
            }

            if (!map.TryGetValue("RepoRoot", out var repoRoot)
                || !map.TryGetValue("CaseId", out var caseId))
            {
                return null;
            }

            var visible = true;
            if (map.TryGetValue("Visible", out var visibleText))
            {
                visible = !string.Equals(visibleText, "false", StringComparison.OrdinalIgnoreCase);
            }

            return new Options
            {
                CaseId = caseId,
                RepoRoot = Path.GetFullPath(repoRoot),
                Visible = visible,
            };
        }

        internal sealed class Options
        {
            public string CaseId { get; set; }
            public string RepoRoot { get; set; }
            public bool Visible { get; set; } = true;
        }
    }
}
