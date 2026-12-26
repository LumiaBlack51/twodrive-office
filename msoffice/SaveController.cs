using System;
using System.Collections.Generic;
using System.IO;

namespace TwoDrive.Office
{
    public sealed class Stamp : IEquatable<Stamp>
    {
        public long Length, Write, Created;
        public static Stamp Read(string path)
        {
            var file = new FileInfo(path);
            if (!file.Exists) throw new IOException("原文件已移动或删除");
            return new Stamp { Length = file.Length, Write = file.LastWriteTimeUtc.Ticks,
                               Created = file.CreationTimeUtc.Ticks };
        }
        public bool Equals(Stamp other)
        {
            return other != null && Length == other.Length && Write == other.Write && Created == other.Created;
        }
    }

    public sealed class SaveController
    {
        sealed class Session
        {
            public string Path;
            public string Status = WaitingStatus;
            public string BusyStatus;
            public Stamp Expected;
            public DateTime Due;
            public bool Paused, Failed;
            public bool? Eligible;

            public bool CheckStamp(Stamp current)
            {
                if (Expected.Equals(current)) return true;
                Paused = true;
                Status = "磁盘文件已变化，自动保存已暂停，请核对版本后重新打开文档";
                return false;
            }
        }
        readonly Dictionary<string, Session> sessions = new Dictionary<string, Session>();
        readonly IRootGuard guard;
        readonly TimeSpan interval;
        bool saving;
        internal const string WaitingStatus = "等待 TwoDrive 内已命名的文档";
        const string EnabledStatus = "此文档自动保存已开启";
        const string UnsupportedStatus = "此文档暂不支持自动保存，请手动保存";
        public SaveController(IRootGuard guard, int seconds)
        {
            if (seconds < 5 || seconds > 3600) throw new ArgumentOutOfRangeException("seconds");
            this.guard = guard;
            interval = TimeSpan.FromSeconds(seconds);
        }

        public string StatusFor(IDocument document)
        {
            Session state;
            return sessions.TryGetValue(document.Key, out state) ? state.BusyStatus ?? state.Status : WaitingStatus;
        }

        public bool IsPaused(IDocument document)
        {
            Session state;
            return sessions.TryGetValue(document.Key, out state) && state.Paused;
        }
        public bool IsEnabled(IDocument document)
        {
            try
            {
                guard.Validate(document.FullName);
                Session state;
                return sessions.TryGetValue(document.Key,out state) && state.Eligible == true && !state.Paused;
            }
            catch (Exception) { return false; }
        }
        public void Pause(IDocument document, bool paused)
        {
            Session state;
            if (!sessions.TryGetValue(document.Key, out state))
            {
                state = new Session();
                sessions.Add(document.Key, state);
            }
            state.Paused = paused;
            state.BusyStatus = null;
            state.Status = paused ? "此文档自动保存已暂停" : state.Eligible == false ? UnsupportedStatus : EnabledStatus;
        }
        public void ForgetExcept(HashSet<string> open)
        {
            foreach (string key in new List<string>(sessions.Keys))
                if (!open.Contains(key)) sessions.Remove(key);
        }
        public void Tick(IDocument document, DateTime now, bool force)
        {
            if (saving) return;
            saving = true;
            try
            {
                Session state;
                if (!sessions.TryGetValue(document.Key, out state))
                {
                    state = new Session();
                    sessions.Add(document.Key, state);
                }
                if (state.Paused) return;
                state.BusyStatus = null;
                string path = document.FullName;
                guard.Validate(path);
                var stamp = Stamp.Read(path);
                // Never silently move an existing session to a Save As target.
                if (state.Path != null && !String.Equals(state.Path, path, StringComparison.OrdinalIgnoreCase))
                {
                    state.Paused = true;
                    state.Status = "另存位置已变化；请重新打开文档后启用";
                    return;
                }
                if (state.Path == null)
                {
                    state.Path = path;
                    state.Expected = stamp;
                    state.Due = now + interval;
                }
                // Office's clean flag says nothing about external writes. Only
                // a confirmed Save below may advance this session's baseline.
                if (!state.CheckStamp(stamp)) return;
                // Keep the original stamp if the first eligibility probe throws.
                // Retry the probe without accepting a later disk version.
                if (!state.Eligible.HasValue)
                {
                    state.Eligible = document.Eligible;
                    state.Status = state.Eligible.Value ? EnabledStatus : UnsupportedStatus;
                }
                var host = document as IHostReadiness;
                if (state.Eligible.Value && host != null) state.BusyStatus = host.BusyStatus;
                if (document.Saved)
                {
                    state.Due = now + interval;
                    if (state.Failed)
                        state.Status = "此文档当前没有待保存修改";
                    state.Failed = false;
                    return;
                }
                if (state.BusyStatus != null || (!force && now < state.Due)) return;
                // Potentially expensive package validation runs on first sight
                // and before a real save, not every timer tick/ribbon redraw.
                state.Eligible = document.Eligible;
                if (!state.Eligible.Value)
                {
                    state.Due = now + interval;
                    state.Status = UnsupportedStatus;
                    return;
                }
                if (host != null)
                {
                    state.BusyStatus = host.BusyStatus;
                    if (state.BusyStatus != null) return;
                }
                // Repeat immediately before the native Save; no export/format
                // conversion and never assign Office's Saved property ourselves.
                guard.Validate(path);
                if (!state.CheckStamp(Stamp.Read(path))) return;
                document.Save();
                if (!document.Saved) throw new IOException("Office 尚未确认保存完成");
                state.Expected = Stamp.Read(path);
                state.Due = now + interval;
                state.Failed = false;
                state.Status = "已保存到本地；云端上传由 TwoDrive 完成";
            }
            catch (Exception)
            {
                // Keep the document dirty and back off. No raw private path,
                // password, COM exception or dialog is emitted from a timer.
                Session state;
                if (sessions.TryGetValue(document.Key, out state))
                {
                    state.BusyStatus = null;
                    state.Failed = true;
                    state.Due = now + interval;
                    state.Status = "自动保存未完成；修改仍在 Office 中，请检查连接或手动保存";
                }
            }
            finally { saving = false; }
        }
    }
}
