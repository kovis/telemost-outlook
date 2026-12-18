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
