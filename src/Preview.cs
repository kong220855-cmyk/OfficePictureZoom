using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Threading;

namespace OfficePictureZoom
{
    // A single handoff owns both ends of the transfer on the Office side.
    // Never capture the host or access a COM object on the pool thread.
    internal sealed class Preview : IDisposable
    {
        private readonly Picture image;
        private Process child;

        private Preview(Picture image) { this.image = image; }

        internal static bool Open(Picture image)
        {
            var transfer = new Preview(image);
            bool queued = false;
            try
            {
                string dir = Path.GetDirectoryName(typeof(Connect).Assembly.Location);
                string exe = Path.Combine(dir, "OfficePictureZoom.Viewer.v12.exe");
                string args = image.Arguments + " " + image.Length.ToString(CultureInfo.InvariantCulture);
                transfer.child = Process.Start(new ProcessStartInfo(exe, args) {
                    UseShellExecute = false, RedirectStandardInput = true, CreateNoWindow = true,
                    WorkingDirectory = dir
                });
                queued = transfer.child != null && ThreadPool.QueueUserWorkItem(transfer.Send);
                return queued;
            }
            catch (Exception) { return false; } // Keep the normal Office action if launch failed.
            finally { if (!queued) transfer.Dispose(); }
        }

        private void Send(object unused)
        {
            try { image.WriteTo(child.StandardInput.BaseStream); }
            catch (Exception) { } // The window can be closed during the transfer.
            finally { Dispose(); }
        }

        public void Dispose()
        {
            try { image.Dispose(); } catch (Exception) { }
            if (child == null) return;
            try { child.StandardInput.BaseStream.Dispose(); } catch (Exception) { }
            try { child.Dispose(); } catch (Exception) { }
            child = null;
        }
    }
}
