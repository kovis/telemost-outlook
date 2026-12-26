using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using TelemostJoin.Addin.UI;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace TelemostJoin.Addin.Services
{
    /// <summary>
    /// Polls the default calendar. Outlook reminders are not required:
    /// the link opens a few seconds before the start even when the reminder popup is silent.
    /// </summary>
    public sealed class CalendarWatch : IDisposable
    {
        const int PollMs = 15000;
        const int FirstPollMs = 5000;
        const int MaxHits = 60;

        readonly Outlook.Application _app;
        readonly JoinState _state;
        readonly Timer _poll;
        readonly Timer _exact;
        readonly HashSet<string> _prompts = new HashSet<string>(StringComparer.Ordinal);
        readonly Dictionary<string, EarlyAlertForm> _alerts = new Dictionary<string, EarlyAlertForm>(StringComparer.Ordinal);
        readonly Dictionary<string, DateTime> _snoozeUntil = new Dictionary<string, DateTime>(StringComparer.Ordinal);
        readonly HashSet<string> _seen = new HashSet<string>(StringComparer.Ordinal);
        readonly Dictionary<string, string> _bodyCache = new Dictionary<string, string>(StringComparer.Ordinal);
        readonly Dictionary<string, int> _fails = new Dictionary<string, int>(StringComparer.Ordinal);
        readonly List<string> _justCanceled = new List<string>();
        DateTime _armedFor = DateTime.MinValue;
        int _armCount;
        bool _inScan;
        bool _scanAgain;
        bool _stopped;
        bool _loggedFirst;
        bool _intervalSet;
        DateTime _nextPublishUtc;
        bool _forcePublish;
        bool _ignoreCalendar;
        Outlook.MAPIFolder _calendar;
        Outlook.Items _calendarItems;

        sealed class Hit
        {
            public string Key;
            public string Subject;
            public DateTime Start;
            public DateTime End;
            public string Url;
        }

        public CalendarWatch(Outlook.Application app)
            : this(app, new JoinState())
        {
        }

        public CalendarWatch(Outlook.Application app, JoinState state)
        {
            _app = app;
            _state = state;
            _poll = new Timer();
            _poll.Interval = FirstPollMs;
            _poll.Tick += OnPoll;
            _exact = new Timer();
            _exact.Tick += OnExact;
        }

        public void Start()
        {
            OutlookPresence.Pulse();
            try { _app.Reminder += OnReminder; }
            catch (Exception ex) { AddinLog.Error("Reminder subscribe", ex); }
            HookCalendar();
            _poll.Start();
            AddinLog.Info("Наблюдение календаря запущено");
        }

        public void Dispose()
        {
            _stopped = true;
            try
            {
                JoinSettings settings = JoinSettings.Load();
                if (settings.Enabled) PublishSchedule(settings.SkipTentative, true);
            }
            catch (Exception ex) { AddinLog.Error("Список встреч", ex); }
            OutlookPresence.Stop();
            UnhookCalendar();
            try { _app.Reminder -= OnReminder; } catch { }
            try { _poll.Stop(); _poll.Dispose(); } catch { }
            try { _exact.Stop(); _exact.Dispose(); } catch { }
            CloseAllAlerts();
        }

        void HookCalendar()
        {
            try
            {
                _calendar = _app.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderCalendar);
                _calendarItems = _calendar.Items;
                _calendarItems.ItemAdd += OnCalendarChanged;
                _calendarItems.ItemChange += OnCalendarChanged;
            }
            catch (Exception ex) { AddinLog.Error("Календарь", ex); }
        }

        void UnhookCalendar()
        {
            try
            {
                if (_calendarItems != null)
                {
                    _calendarItems.ItemAdd -= OnCalendarChanged;
                    _calendarItems.ItemChange -= OnCalendarChanged;
                }
            }
            catch { }
            Release(_calendarItems);
            Release(_calendar);
            _calendarItems = null;
            _calendar = null;
        }

        void OnCalendarChanged(object item)
        {
            if (_stopped || item == null || _ignoreCalendar) return;
            // The organizer may add or replace the Telemost link after the body was read.
            _bodyCache.Clear();
            _forcePublish = true;
            Scan();
        }

        void OnReminder(object item)
        {
            if (_stopped || item == null) return;
            AddinLog.Info("Сработало напоминание Outlook, проверяю календарь");
            Scan();
        }

        void OnPoll(object sender, EventArgs e)
        {
            if (!_intervalSet)
            {
                _intervalSet = true;
                _poll.Interval = PollMs;
            }
            Scan();
        }

        void OnExact(object sender, EventArgs e)
        {
            try { _exact.Stop(); } catch { }
            _armedFor = DateTime.MinValue;
            Scan();
        }

        void Scan()
        {
            if (_stopped) return;
            if (_inScan)
            {
                _scanAgain = true;
                return;
            }
            _inScan = true;
            try
            {
                int passes = 0;
                do
                {
                    _scanAgain = false;
                    OutlookPresence.Pulse();
                    JoinSettings settings = JoinSettings.Load();
                    if (!settings.Enabled) return;
                    bool force = _forcePublish;
                    _forcePublish = false;
                    try { PublishSchedule(settings.SkipTentative, force); }
                    catch (Exception ex) { AddinLog.Error("Список встреч", ex); }
                    DropCanceled();
                    List<Hit> hits = Collect(settings.SkipTentative);
                    DropCanceled();
                    for (int i = 0; i < hits.Count; i++)
                        Consider(hits[i], settings);
                }
                while ((_scanAgain || _forcePublish) && ++passes < 3);
            }
            catch (Exception ex)
            {
                AddinLog.Error("Scan", ex);
            }
            finally
            {
                _inScan = false;
            }
        }

        List<Hit> Collect(bool skipTentative)
        {
            return CollectRange(DateTime.Today.AddDays(-1), DateTime.Now.AddMinutes(10), true, false, skipTentative);
        }

        /// <summary>
        /// Next Telemost meeting that has not started yet. Does not mark it opened.
        /// </summary>
        public bool TryPeekNext(out string subject, out string url, out DateTime when)
        {
            subject = null;
            url = null;
            when = DateTime.MinValue;
            List<Hit> hits = CollectRange(DateTime.Now.AddHours(-6), DateTime.Now.AddDays(14), false, true, JoinSettings.Load().SkipTentative);
            Hit next = null;
            DateTime now = DateTime.Now;
            for (int i = 0; i < hits.Count; i++)
            {
                Hit hit = hits[i];
                DateTime end = hit.End <= hit.Start ? hit.Start.AddMinutes(30) : hit.End;
                if (now >= end || hit.Start <= now) continue;
                if (next == null || hit.Start < next.Start)
                    next = hit;
            }
            if (next == null) return false;
            subject = next.Subject;
            url = next.Url;
            when = next.Start;
            return true;
        }

        List<Hit> CollectRange(DateTime from, DateTime to, bool logFirstScan, bool alwaysReadBody, bool skipTentative)
        {
            var hits = new List<Hit>();
            Outlook.MAPIFolder cal = null;
            Outlook.Items items = null;
            Outlook.Items filtered = null;
            bool previousIgnore = _ignoreCalendar;
            _ignoreCalendar = true;
            try
            {
                cal = _app.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderCalendar);
                items = cal.Items;
                // IncludeRecurrences only works when Sort happens before Restrict.
                items.IncludeRecurrences = true;
                items.Sort("[Start]");
                string filter = "[Start] >= '" + OutlookDate(from) + "' AND [Start] <= '" + OutlookDate(to) + "'";
                filtered = items.Restrict(filter);
                bool first = logFirstScan && !_loggedFirst;
                if (first)
                {
                    _loggedFirst = true;
                    AddinLog.Info("Первый просмотр: " + filter);
                }
                object raw = filtered.GetFirst();
                int n = 0;
                int limit = alwaysReadBody ? 120 : MaxHits;
                var doomed = new List<Outlook.AppointmentItem>();
                while (raw != null && n < limit)
                {
                    n++;
                    Outlook.AppointmentItem appt = raw as Outlook.AppointmentItem;
                    bool hold = false;
                    try
                    {
                        if (appt != null && Cancelled(appt))
                        {
                            // Delete after the Restrict loop: deleting the current item skips the next one.
                            doomed.Add(appt);
                            hold = true;
                        }
                        else if (appt != null)
                        {
                            Hit hit = TryMap(appt, alwaysReadBody, skipTentative);
                            if (hit != null) hits.Add(hit);
                        }
                    }
                    catch (Exception ex)
                    {
                        AddinLog.Error("Встреча", ex);
                    }
                    finally
                    {
                        if (!hold) Release(raw);
                    }
                    raw = filtered.GetNext();
                }
                for (int i = 0; i < doomed.Count; i++)
                {
                    Outlook.AppointmentItem appt = doomed[i];
                    try
                    {
                        string subject = "";
                        try { subject = appt.Subject; } catch { }
                        appt.Delete();
                        AddinLog.Info("Удалена отменённая встреча: " + subject);
                    }
                    catch (Exception ex)
                    {
                        AddinLog.Error("Удаление отменённой встречи", ex);
                    }
                    finally
                    {
                        Release(appt);
                    }
                }
                if (n >= limit) AddinLog.Info("Остановлен просмотр на " + limit + " встречах");
                if (first) AddinLog.Info("Ссылок Телемоста в окне: " + hits.Count);
            }
            finally
            {
                _ignoreCalendar = previousIgnore;
                Release(filtered);
                Release(items);
                Release(cal);
            }
            return hits;
        }

        /// <summary>
        /// A cancelled meeting stays on the calendar until somebody deletes it.
        /// Remember its key so an open card can close, then the caller deletes the item.
        /// The series master is never deleted: only this occurrence.
        /// </summary>
        bool Cancelled(Outlook.AppointmentItem appt)
        {
            if (appt.RecurrenceState == Outlook.OlRecurrenceState.olApptMaster) return false;
            int status = 0;
            try { status = (int)appt.MeetingStatus; } catch { }
            string subject = null;
            try { subject = appt.Subject; } catch { }
            if (!JoinPlan.CanceledStatus(status) && !JoinPlan.CanceledSubject(subject)) return false;
            string key = KeyOf(appt);
            if (!string.IsNullOrEmpty(key)) _justCanceled.Add(key);
            return true;
        }

        void DropCanceled()
        {
            for (int i = 0; i < _justCanceled.Count; i++)
            {
                string key = _justCanceled[i];
                _prompts.Remove(key);
                _snoozeUntil.Remove(key);
                CloseAlert(key);
            }
            _justCanceled.Clear();
        }

        static string KeyOf(Outlook.AppointmentItem appt)
        {
            DateTime start = appt.Start;
            string globalId = null;
            try { globalId = appt.GlobalAppointmentID; } catch { }
            if (string.IsNullOrEmpty(globalId))
            {
                try { globalId = appt.EntryID; } catch { }
            }
            return TelemostLinks.OccurrenceKey(globalId, start);
        }

        Hit TryMap(Outlook.AppointmentItem appt, bool alwaysReadBody, bool skipTentative)
        {
            if (appt.RecurrenceState == Outlook.OlRecurrenceState.olApptMaster) return null;
            bool canceled = false;
            bool declined = false;
            bool tentative = false;
            bool notResponded = false;
            try { canceled = JoinPlan.CanceledStatus((int)appt.MeetingStatus); } catch { }
            if (!canceled)
            {
                try { canceled = JoinPlan.CanceledSubject(appt.Subject); } catch { }
            }
            try { declined = appt.ResponseStatus == Outlook.OlResponseStatus.olResponseDeclined; } catch { }
            try { tentative = appt.ResponseStatus == Outlook.OlResponseStatus.olResponseTentative; } catch { }
            try { notResponded = appt.ResponseStatus == Outlook.OlResponseStatus.olResponseNotResponded; } catch { }
            bool allDay = false;
            try { allDay = appt.AllDayEvent; } catch { }
            if (JoinPlan.Skip(allDay, canceled, declined, tentative, skipTentative, notResponded)) return null;

            DateTime start = appt.Start;
            DateTime end = appt.End;
            string globalId = null;
            try { globalId = appt.GlobalAppointmentID; } catch { }
            if (string.IsNullOrEmpty(globalId))
            {
                try { globalId = appt.EntryID; } catch { }
            }
            string key = TelemostLinks.OccurrenceKey(globalId, start);
            string location = null;
            try { location = appt.Location; } catch { }
            string url = TelemostLinks.Extract(location);
            if (url == null && (alwaysReadBody || Relevant(start, end)))
            {
                string cached;
                if (_bodyCache.TryGetValue(key, out cached)) url = cached.Length == 0 ? null : cached;
                else
                {
                    string body = null;
                    try { body = appt.Body; } catch { }
                    url = TelemostLinks.Extract(body);
                    if (_bodyCache.Count > 200) _bodyCache.Clear();
                    _bodyCache[key] = url ?? "";
                }
            }
            if (url == null) return null;
            string subject = null;
            try { subject = appt.Subject; } catch { }
            var hit = new Hit();
            hit.Key = key;
            hit.Subject = subject ?? "";
            hit.Start = start;
            hit.End = end;
            hit.Url = url;
            return hit;
        }

        static bool Relevant(DateTime start, DateTime end)
        {
            DateTime now = DateTime.Now;
            if (end <= start) end = start.AddMinutes(30);
            return now < end && start <= now.AddMinutes(10);
        }

        void Consider(Hit hit, JoinSettings settings)
        {
            if (_seen.Add(hit.Key))
                AddinLog.Info("В календаре: " + hit.Subject + " " + hit.Start.ToString("g"));

            if (_state.IsOpened(hit.Key) || _state.IsDismissed(hit.Key)) return;

            DateTime now = DateTime.Now;
            JoinDecision decision = JoinPlan.Decide(
                now, hit.Start, hit.End, settings.GraceMinutes, settings.LatePrompt);
            if (decision == JoinDecision.AutoOpen)
            {
                OpenNow(hit);
                return;
            }
            if (decision == JoinDecision.Prompt)
            {
                if (IsSnoozed(hit.Key, now)) return;
                if (!_prompts.Contains(hit.Key)) ShowPrompt(hit, settings);
                return;
            }
            if (_prompts.Contains(hit.Key))
            {
                Arm(JoinPlan.OpenAt(hit.Start));
                return;
            }
            if (IsSnoozed(hit.Key, now))
            {
                ArmUpcoming(hit, settings);
                return;
            }
            if (JoinPlan.ShouldWarn(now, hit.Start, settings.WarnMinutes))
            {
                ShowEarly(hit, settings);
                Arm(JoinPlan.OpenAt(hit.Start));
                return;
            }
            ArmUpcoming(hit, settings);
        }

        bool IsSnoozed(string key, DateTime now)
        {
            DateTime until;
            if (!_snoozeUntil.TryGetValue(key, out until)) return false;
            if (now >= until)
            {
                _snoozeUntil.Remove(key);
                return false;
            }
            return true;
        }

        void ArmUpcoming(Hit hit, JoinSettings settings)
        {
            DateTime now = DateTime.Now;
            DateTime wake = JoinPlan.OpenAt(hit.Start);
            if (settings.WarnMinutes > 0)
            {
                DateTime warnAt = hit.Start.AddMinutes(-settings.WarnMinutes);
                if (warnAt > now) wake = warnAt;
            }
            DateTime snooze;
            if (_snoozeUntil.TryGetValue(hit.Key, out snooze) && snooze > now && snooze < wake)
                wake = snooze;
            Arm(wake);
        }

        void ShowEarly(Hit hit, JoinSettings settings)
        {
            _prompts.Add(hit.Key);
            try
            {
                var form = new EarlyAlertForm(hit.Subject, hit.Start, settings.PlaySound);
                _alerts[hit.Key] = form;
                form.StartReached += delegate
                {
                    OpenNow(hit);
                };
                form.FormClosed += delegate
                {
                    bool suppress = form.SuppressCloseAction;
                    bool open = form.OpenRequested;
                    bool skip = form.SkipRequested;
                    DateTime? snooze = form.SnoozeUntil;
                    _prompts.Remove(hit.Key);
                    _alerts.Remove(hit.Key);
                    if (suppress) return;
                    if (open)
                    {
                        _snoozeUntil.Remove(hit.Key);
                        _state.MarkOpened(hit.Key);
                        if (!TelemostLauncher.TryOpen(hit.Url))
                        {
                            _state.ClearOpened(hit.Key);
                            NoteFailure(hit.Key, hit.Subject);
                            return;
                        }
                        AddinLog.Info("Открыта из предупреждения: " + hit.Subject);
                    }
                    else if (skip)
                    {
                        _snoozeUntil.Remove(hit.Key);
                        _state.MarkDismissed(hit.Key);
                        AddinLog.Info("Пропущена: " + hit.Subject);
                    }
                    else if (snooze.HasValue)
                    {
                        if (snooze.Value <= DateTime.Now)
                        {
                            Scan();
                        }
                        else
                        {
                            _snoozeUntil[hit.Key] = snooze.Value;
                            AddinLog.Info("Предупреждение вернётся в " + snooze.Value.ToString("t") + ": " + hit.Subject);
                            Arm(snooze.Value);
                        }
                    }
                };
                form.Show();
                AddinLog.Info("Предупреждение: " + hit.Subject + " " + hit.Start.ToString("t"));
            }
            catch (Exception ex)
            {
                _prompts.Remove(hit.Key);
                _alerts.Remove(hit.Key);
                AddinLog.Error("Предупреждение", ex);
            }
        }

        void CloseAlert(string key)
        {
            EarlyAlertForm form;
            if (!_alerts.TryGetValue(key, out form)) return;
            form.SuppressCloseAction = true;
            try { form.Close(); } catch { }
        }

        void CloseAllAlerts()
        {
            var keys = new string[_alerts.Count];
            _alerts.Keys.CopyTo(keys, 0);
            for (int i = 0; i < keys.Length; i++) CloseAlert(keys[i]);
        }

        void OpenNow(Hit hit)
        {
            if (_state.IsOpened(hit.Key) || _state.IsDismissed(hit.Key)) return;
            _state.MarkOpened(hit.Key);
            if (!TelemostLauncher.TryOpen(hit.Url))
            {
                _state.ClearOpened(hit.Key);
                NoteFailure(hit.Key, hit.Subject);
                return;
            }
            AddinLog.Info("Открыта ссылка: " + hit.Subject);
        }

        void ShowPrompt(Hit hit, JoinSettings settings)
        {
            _prompts.Add(hit.Key);
            try
            {
                var form = new LateJoinForm(hit.Subject, hit.Start, hit.End);
                form.FormClosed += delegate
                {
                    _prompts.Remove(hit.Key);
                    if (form.OpenRequested)
                    {
                        _state.MarkOpened(hit.Key);
                        if (!TelemostLauncher.TryOpen(hit.Url))
                        {
                            _state.ClearOpened(hit.Key);
                            NoteFailure(hit.Key, hit.Subject);
                            return;
                        }
                        AddinLog.Info("Открыта из вопроса: " + hit.Subject);
                    }
                    else if (form.SkipRequested)
                    {
                        _snoozeUntil.Remove(hit.Key);
                        _state.MarkDismissed(hit.Key);
                        AddinLog.Info("Пропущена: " + hit.Subject);
                    }
                    else
                    {
                        DateTime? snooze = form.SnoozeUntil;
                        if (snooze.HasValue && snooze.Value > DateTime.Now)
                            _snoozeUntil[hit.Key] = snooze.Value;
                    }
                };
                if (settings.PlaySound && !AlarmSound.TryPlayBurst()) form.ShowSilenced();
                form.Show();
            }
            catch (Exception ex)
            {
                _prompts.Remove(hit.Key);
                AddinLog.Error("Вопрос", ex);
            }
        }

        void NoteFailure(string key, string subject)
        {
            int n;
            _fails.TryGetValue(key, out n);
            n++;
            _fails[key] = n;
            AddinLog.Info("Не удалось открыть ссылку (" + n + "): " + subject);
            if (n >= 3) _state.MarkDismissed(key);
        }

        void Arm(DateTime start)
        {
            DateTime now = DateTime.Now;
            if (start <= now) return;
            if ((start - now).TotalMinutes > 10) return;
            if (_exact.Enabled && _armedFor != DateTime.MinValue && start >= _armedFor) return;
            if (_armedFor == start) _armCount++;
            else
            {
                _armedFor = start;
                _armCount = 1;
            }
            if (_armCount > 8) return;
            int ms = (int)(start - now).TotalMilliseconds;
            if (ms < 250) ms = 250;
            if (ms > 600000) ms = 600000;
            _exact.Interval = ms;
            _exact.Start();
        }

        void PublishSchedule(bool skipTentative, bool force)
        {
            if (!force && DateTime.UtcNow < _nextPublishUtc) return;
            _nextPublishUtc = DateTime.UtcNow.AddMinutes(2);
            List<Hit> wide = CollectRange(
                DateTime.Now.AddHours(-1), DateTime.Now.AddHours(36), false, true, skipTentative);
            var notes = new List<ScheduledMeeting>();
            DateTime now = DateTime.Now;
            for (int i = 0; i < wide.Count; i++)
            {
                Hit hit = wide[i];
                DateTime end = hit.End <= hit.Start ? hit.Start.AddMinutes(30) : hit.End;
                if (now >= end) continue;
                var note = new ScheduledMeeting();
                note.Key = hit.Key;
                note.Subject = hit.Subject;
                note.Start = hit.Start;
                note.End = hit.End;
                note.Url = hit.Url;
                notes.Add(note);
            }
            MeetingSchedule.Save(notes);
        }

        static string OutlookDate(DateTime dt)
        {
            return dt.ToString("g", CultureInfo.CurrentCulture);
        }

        static void Release(object com)
        {
            if (com == null) return;
            try { Marshal.ReleaseComObject(com); } catch { }
        }
    }
}
