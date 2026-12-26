using System;

namespace TelemostJoin.Addin.Services
{
    public enum JoinDecision
    {
        Ignore = 0,
        AutoOpen = 1,
        Prompt = 2
    }

    public static class JoinPlan
    {
        public const int LeadSeconds = 5;
        public const int LateHoldSeconds = 120;

        public static DateTime OpenAt(DateTime start)
        {
            return start.AddSeconds(-LeadSeconds);
        }
        public static bool Skip(bool allDay, bool canceled, bool declined)
        {
            return Skip(allDay, canceled, declined, false, false);
        }

        public static bool Skip(bool allDay, bool canceled, bool declined, bool tentative, bool skipTentative)
        {
            return Skip(allDay, canceled, declined, tentative, skipTentative, false);
        }

        public static bool Skip(bool allDay, bool canceled, bool declined, bool tentative, bool skipTentative, bool notResponded)
        {
            if (allDay || canceled || declined || notResponded) return true;
            return skipTentative && tentative;
        }

        /// <summary>
        /// 5 is olMeetingCanceled, 7 is olMeetingReceivedAndCanceled.
        /// A received meeting that the organizer later cancels is 7, not 5.
        /// </summary>
        public static bool CanceledStatus(int meetingStatus)
        {
            return meetingStatus == 5 || meetingStatus == 7;
        }

        /// <summary>Outlook prefixes the subject when it keeps a cancelled meeting on the calendar.</summary>
        public static bool CanceledSubject(string subject)
        {
            if (string.IsNullOrEmpty(subject)) return false;
            string text = subject.TrimStart();
            return Starts(text, "Отменено:")
                || Starts(text, "Отмена:")
                || Starts(text, "Canceled:")
                || Starts(text, "Cancelled:");
        }

        static bool Starts(string text, string prefix)
        {
            return text.StartsWith(prefix, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Auto-open from a few seconds before the start through the grace
        /// window. Later, while the meeting still goes on, ask once.
        /// </summary>
        public static JoinDecision Decide(DateTime now, DateTime start, DateTime end, int graceMinutes, bool latePrompt)
        {
            graceMinutes = JoinSettings.ClampGrace(graceMinutes);
            if (end <= start) end = start.AddMinutes(30);
            if (now >= end || now < OpenAt(start)) return JoinDecision.Ignore;
            if ((now - start).TotalMinutes <= graceMinutes) return JoinDecision.AutoOpen;
            return latePrompt ? JoinDecision.Prompt : JoinDecision.Ignore;
        }

        public static bool ShouldWarn(DateTime now, DateTime start, int warnMinutes)
        {
            warnMinutes = JoinSettings.ClampWarn(warnMinutes);
            if (warnMinutes <= 0) return false;
            if (now >= start) return false;
            return (start - now).TotalMinutes <= warnMinutes;
        }

        /// <summary>
        /// Closing the warning must not cancel the meeting. Come back once,
        /// and always by the last seconds before the start.
        /// </summary>
        public static DateTime SnoozeWake(DateTime now, DateTime start, int snoozeSeconds, int lastChanceSeconds)
        {
            if (snoozeSeconds < 1) snoozeSeconds = 1;
            if (lastChanceSeconds < 0) lastChanceSeconds = 0;
            DateTime last = start.AddSeconds(-lastChanceSeconds);
            if (now >= last) return OpenAt(start);
            DateTime wake = now.AddSeconds(snoozeSeconds);
            if (wake > last) wake = last;
            if (wake <= now) wake = now.AddSeconds(1);
            return wake;
        }
    }
}
