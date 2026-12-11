using System;
using System.Globalization;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows.Threading;
using ExcelTemplateAutomationTool.Core.IO;

namespace ExcelTemplateAutomationTool.UI.Services
{
    public sealed class GenerationCooldownGate
    {
        private readonly object _syncRoot = new object();
        private readonly string _stateFile;
        private readonly TimeSpan _cooldown;
        private readonly DispatcherTimer _expiryTimer;

        public GenerationCooldownGate(string stateFile, TimeSpan cooldown)
        {
            _stateFile = stateFile ?? throw new ArgumentNullException(nameof(stateFile));
            _cooldown = cooldown;
            _expiryTimer = new DispatcherTimer(DispatcherPriority.Background);
            _expiryTimer.Tick += ExpiryTimer_Tick;
            ScheduleExpiryNotification();
        }

        public event EventHandler StateChanged;

        public bool IsCoolingDown()
        {
            return GetRemaining() > TimeSpan.Zero;
        }

        public bool IsCoolingDown(string operation)
        {
            return GetRemaining(operation) > TimeSpan.Zero;
        }

        public TimeSpan GetRemaining()
        {
            return GetRemaining(null);
        }

        public TimeSpan GetRemaining(string operation)
        {
            lock (_syncRoot)
            {
                return GetRemainingCore(DateTime.UtcNow, operation);
            }
        }

        public bool TryStart(string operation, out TimeSpan remaining)
        {
            lock (_syncRoot)
            {
                operation = NormalizeOperation(operation);
                remaining = GetRemainingCore(DateTime.UtcNow, operation);
                if (remaining > TimeSpan.Zero)
                {
                    ScheduleExpiryNotification();
                    return false;
                }

                WriteState(DateTime.UtcNow, operation);
                remaining = _cooldown;
                ScheduleExpiryNotification();
            }

            StateChanged?.Invoke(this, EventArgs.Empty);
            return true;
        }

        public string GetWaitMessage()
        {
            return GetWaitMessage(null);
        }

        public string GetWaitMessage(string operation)
        {
            var remaining = GetRemaining(operation);
            var seconds = Math.Max(1, (int)Math.Ceiling(remaining.TotalSeconds));
            return "同一种成品两分钟内最多生成一次，请等待约 " + seconds + " 秒后再试。";
        }

        private TimeSpan GetRemainingCore(DateTime nowUtc, string operation)
        {
            var state = ReadState();
            if (state.Count == 0)
            {
                return TimeSpan.Zero;
            }

            if (!string.IsNullOrWhiteSpace(operation))
            {
                DateTime started;
                return state.TryGetValue(NormalizeOperation(operation), out started)
                    ? GetRemaining(started, nowUtc)
                    : TimeSpan.Zero;
            }

            return state.Values.Select(started => GetRemaining(started, nowUtc)).DefaultIfEmpty(TimeSpan.Zero).Max();
        }

        private Dictionary<string, DateTime> ReadState()
        {
            var state = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
            try
            {
                if (!File.Exists(_stateFile))
                {
                    return state;
                }

                var lines = File.ReadAllLines(_stateFile);
                long ticks;
                if (lines.Length > 0 && long.TryParse(lines[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out ticks))
                {
                    var legacyOperation = lines.Length > 1 ? NormalizeOperation(lines[1]) : "Generation";
                    state[legacyOperation] = new DateTime(ticks, DateTimeKind.Utc);
                    return state;
                }

                var startIndex = lines.Length > 0 && string.Equals(lines[0], "v2", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
                for (var index = startIndex; index < lines.Length; index++)
                {
                    var parts = lines[index].Split(new[] { '\t' }, 2);
                    if (parts.Length == 2 && long.TryParse(parts[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out ticks))
                    {
                        state[NormalizeOperation(parts[0])] = new DateTime(ticks, DateTimeKind.Utc);
                    }
                }
            }
            catch
            {
            }
            return state;
        }

        private void WriteState(DateTime startedUtc, string operation)
        {
            var directory = Path.GetDirectoryName(Path.GetFullPath(_stateFile));
            Directory.CreateDirectory(directory);
            var temporaryFile = Path.Combine(directory, ".generation-state." + Guid.NewGuid().ToString("N") + ".tmp");
            var state = ReadState()
                .Where(item => GetRemaining(item.Value, startedUtc) > TimeSpan.Zero)
                .ToDictionary(item => item.Key, item => item.Value, StringComparer.OrdinalIgnoreCase);
            state[NormalizeOperation(operation)] = startedUtc;
            var lines = new List<string> { "v2" };
            lines.AddRange(state.OrderBy(item => item.Key, StringComparer.OrdinalIgnoreCase)
                .Select(item => item.Key + "\t" + item.Value.Ticks.ToString(CultureInfo.InvariantCulture)));
            File.WriteAllLines(temporaryFile, lines);
            SafeFilePromoter.Promote(temporaryFile, _stateFile);
        }

        private void ScheduleExpiryNotification()
        {
            lock (_syncRoot)
            {
                var now = DateTime.UtcNow;
                var remaining = ReadState().Values
                    .Select(started => GetRemaining(started, now))
                    .Where(value => value > TimeSpan.Zero)
                    .DefaultIfEmpty(TimeSpan.Zero)
                    .Min();
                ScheduleExpiryNotification(remaining);
            }
        }

        private void ScheduleExpiryNotification(TimeSpan remaining)
        {
            _expiryTimer.Stop();
            if (remaining <= TimeSpan.Zero)
            {
                return;
            }

            _expiryTimer.Interval = remaining.Add(TimeSpan.FromMilliseconds(150));
            _expiryTimer.Start();
        }

        private void ExpiryTimer_Tick(object sender, EventArgs e)
        {
            _expiryTimer.Stop();
            StateChanged?.Invoke(this, EventArgs.Empty);
            ScheduleExpiryNotification();
        }

        private TimeSpan GetRemaining(DateTime startedUtc, DateTime nowUtc)
        {
            if (startedUtc > nowUtc) return _cooldown;
            var remaining = startedUtc.Add(_cooldown) - nowUtc;
            return remaining > TimeSpan.Zero ? remaining : TimeSpan.Zero;
        }

        private static string NormalizeOperation(string operation)
        {
            var value = (operation ?? string.Empty).Trim().Replace("\t", string.Empty);
            return value.Length == 0 ? "Generation" : value;
        }
    }
}
