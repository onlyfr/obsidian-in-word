#nullable enable
using System;
using System.Diagnostics;
using System.Threading;

namespace ObsidianInWord.Launcher
{
    internal sealed class EditorLaunch : IDisposable
    {
        private readonly object sync = new object();
        private Process? editor;

        internal void StartIfNeeded(CancellationToken token, Func<bool> ready, Func<Process> start)
        {
            lock (sync)
            {
                if (token.IsCancellationRequested || (editor != null && !editor.HasExited) || ready()) return;
                editor?.Dispose();
                editor = null;
                editor = start();
            }
        }

        internal bool Exited
        {
            get { lock (sync) return editor != null && editor.HasExited; }
        }

        public void Dispose()
        {
            lock (sync)
            {
                editor?.Dispose();
                editor = null;
            }
        }
    }
}
