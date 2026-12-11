using System;
using System.Threading;

namespace ExcelTemplateAutomationTool.Core.Models
{
    public sealed class GenerationProgress
    {
        public GenerationProgress(int percentage, string stage, bool canCancel = true)
        {
            Percentage = Math.Max(0, Math.Min(100, percentage));
            Stage = stage ?? string.Empty;
            CanCancel = canCancel;
        }

        public int Percentage { get; }

        public string Stage { get; }

        public bool CanCancel { get; }
    }

    public static class GenerationControl
    {
        public static void Checkpoint(CancellationToken cancellationToken, Action<GenerationProgress> progress, int percentage, string stage, bool canCancel = true)
        {
            cancellationToken.ThrowIfCancellationRequested();
            progress?.Invoke(new GenerationProgress(percentage, stage, canCancel));
        }
    }
}
