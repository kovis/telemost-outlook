using System;
using System.IO;
using TelemostJoin.Addin.Services;

namespace TelemostJoin.Smoke
{
    static class Program
    {
        static int _fails;

        static void Main()
        {
            Expect("https://telemost.yandex.ru/j/9782222523",
                TelemostLinks.Extract("https://telemost.yandex.ru/j/9782222523"));
            Expect("https://telemost.yandex.ru/j/9782222523",
                TelemostLinks.Extract("Место: https://telemost.yandex.ru/j/9782222523 "));
            Expect("https://telemost.360.yandex.ru/j/6376441726",
                TelemostLinks.Extract("https://telemost.360.yandex.ru/j/6376441726"));
            Expect(null, TelemostLinks.Extract("https://zoom.us/j/1"));
            Expect("telemost://https//telemost.yandex.ru/j/9782222523",
                TelemostLinks.ToAppUrl("https://telemost.yandex.ru/j/9782222523"));
            Expect("telemost://https//telemost.360.yandex.ru/j/6376441726",
                TelemostLinks.ToAppUrl("см. https://telemost.360.yandex.ru/j/6376441726"));
            Expect(null, TelemostLinks.ToAppUrl("https://zoom.us/j/1"));
            Expect(null, TelemostLinks.Extract(null));

            DateTime start = new DateTime(2026, 12, 17, 9, 0, 0);
            DateTime end = new DateTime(2026, 12, 17, 9, 20, 0);
            Eq(JoinDecision.Ignore, JoinPlan.Decide(start.AddMinutes(-1), start, end, 3, true), "before");
            Eq(JoinDecision.Ignore, JoinPlan.Decide(start.AddSeconds(-6), start, end, 3, true), "6s early");
            Eq(JoinDecision.AutoOpen, JoinPlan.Decide(JoinPlan.OpenAt(start), start, end, 3, true), "5s early");
            Eq(JoinDecision.AutoOpen, JoinPlan.Decide(start, start, end, 3, true), "at start");
            Eq(JoinDecision.AutoOpen, JoinPlan.Decide(start.AddMinutes(2), start, end, 3, true), "2 min");
            Eq(JoinDecision.Prompt, JoinPlan.Decide(start.AddMinutes(10), start, end, 3, true), "10 min");
            Eq(JoinDecision.Ignore, JoinPlan.Decide(start.AddMinutes(10), start, end, 3, false), "10 min no prompt");
            Eq(JoinDecision.Ignore, JoinPlan.Decide(end, start, end, 3, true), "ended");
            Eq(JoinDecision.AutoOpen, JoinPlan.Decide(start, start, start, 3, true), "zero length");
            Eq(JoinDecision.Ignore, JoinPlan.Decide(start.AddMinutes(40), start, start, 3, true), "zero length ended");
            if (!JoinPlan.Skip(true, false, false)) Fail("all day");
            if (!JoinPlan.Skip(false, true, false)) Fail("canceled");
            if (!JoinPlan.Skip(false, false, true)) Fail("declined");
            if (JoinPlan.Skip(false, false, false)) Fail("normal skipped");
            if (!JoinPlan.Skip(false, false, false, true, true)) Fail("tentative skipped");
            if (JoinPlan.Skip(false, false, false, true, false)) Fail("tentative kept");
            if (!JoinPlan.Skip(false, false, false, false, true, true)) Fail("not responded");
            if (!JoinPlan.CanceledStatus(5) || !JoinPlan.CanceledStatus(7)) Fail("canceled status");
            if (JoinPlan.CanceledStatus(1) || JoinPlan.CanceledStatus(3) || JoinPlan.CanceledStatus(0)) Fail("live status");
            if (!JoinPlan.CanceledSubject("Отменено: стендап")) Fail("ru canceled subject");
            if (!JoinPlan.CanceledSubject("  Canceled: standup")) Fail("en canceled subject");
            if (JoinPlan.CanceledSubject("Обсудить отмену релиза")) Fail("subject merely mentions cancel");

            if (JoinPlan.ShouldWarn(start.AddMinutes(-3), start, 2)) Fail("warn too early");
            if (!JoinPlan.ShouldWarn(start.AddMinutes(-2), start, 2)) Fail("warn at 2");
            if (!JoinPlan.ShouldWarn(start.AddSeconds(-30), start, 2)) Fail("warn at 30s");
            if (JoinPlan.ShouldWarn(start, start, 2)) Fail("warn at start");
            if (JoinPlan.ShouldWarn(start.AddMinutes(-1), start, 0)) Fail("warn disabled");

            DateTime far = start.AddSeconds(-90);
            if (JoinPlan.SnoozeWake(far, start, 45, 20) != far.AddSeconds(45)) Fail("snooze 45");
            DateTime mid = start.AddSeconds(-30);
            if (JoinPlan.SnoozeWake(mid, start, 45, 20) != start.AddSeconds(-20)) Fail("snooze last chance");
            DateTime close = start.AddSeconds(-10);
            if (JoinPlan.SnoozeWake(close, start, 45, 20) != JoinPlan.OpenAt(start)) Fail("snooze inside last chance");

            string schedulePath = Path.Combine(Path.GetTempPath(), "telemost-schedule-" + Guid.NewGuid().ToString("N") + ".txt");
            try
            {
                var saved = new System.Collections.Generic.List<ScheduledMeeting>();
                var meeting = new ScheduledMeeting();
                meeting.Key = "series|202612170100";
                meeting.Subject = "Стендап";
                meeting.Start = start;
                meeting.End = end;
                meeting.Url = "https://telemost.yandex.ru/j/9782222523";
                saved.Add(meeting);
                MeetingSchedule.Save(schedulePath, saved);
                System.Collections.Generic.List<ScheduledMeeting> loaded = MeetingSchedule.Load(schedulePath);
                if (loaded.Count != 1) Fail("schedule count");
                else
                {
                    if (loaded[0].Key != meeting.Key) Fail("schedule key");
                    if (loaded[0].Subject != meeting.Subject) Fail("schedule subject");
                    if (loaded[0].Url != meeting.Url) Fail("schedule url");
                    if (loaded[0].Start != start) Fail("schedule start");
                    if (loaded[0].End != end) Fail("schedule end");
                }
            }
            finally
            {
                try { if (File.Exists(schedulePath)) File.Delete(schedulePath); } catch { }
            }

            string dir = Path.Combine(Path.GetTempPath(), "telemost-join-smoke-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            try
            {
                string path = Path.Combine(dir, "opened.txt");
                var state = new JoinState(path);
                state.MarkOpened("series|202612170100");
                var again = new JoinState(path);
                if (!again.IsOpened("series|202612170100")) Fail("opened not persisted");
                if (again.IsDismissed("series|202612170100")) Fail("opened looks dismissed");
                again.MarkDismissed("series|202612170900");
                again.ClearOpened("series|202612170100");
                var third = new JoinState(path);
                if (third.IsOpened("series|202612170100")) Fail("clear failed");
                if (!third.IsDismissed("series|202612170900")) Fail("dismiss not persisted");
            }
            finally
            {
                try { Directory.Delete(dir, true); } catch { }
            }

            Expect(@"C:\Program Files\Yandex\YandexTelemost\YandexTelemost.exe",
                TelemostLauncher.ExeFromCommand("\"C:\\Program Files\\Yandex\\YandexTelemost\\YandexTelemost.exe\" --conf-url=\"%1\""));
            Expect(@"D:\Apps\YandexTelemost\YandexTelemost.exe",
                TelemostLauncher.ExeFromCommand(@"D:\Apps\YandexTelemost\YandexTelemost.exe --conf-url=%1"));
            Expect(null, TelemostLauncher.ExeFromCommand(null));
            Expect(null, TelemostLauncher.ExeFromCommand("\""));
            string telemost = TelemostLauncher.FindExe();
            if (telemost != null && !telemost.EndsWith("YandexTelemost.exe", StringComparison.OrdinalIgnoreCase))
                Fail("found exe is not YandexTelemost.exe: " + telemost);
            Console.WriteLine("Telemost: " + (telemost ?? "not installed"));

            const long micStart = 134388750840799667;
            if (MicrophoneUse.IsActive(0, 0)) Fail("mic never used looks active");
            if (!MicrophoneUse.IsActive(micStart, 0)) Fail("mic in use not detected");
            if (MicrophoneUse.IsActive(micStart, micStart + 1)) Fail("mic released looks active");

            if (UpdateCheck.ParseVersion("v1.2.10") <= UpdateCheck.ParseVersion("1.2.9")) Fail("version 1.2.10 > 1.2.9");
            if (UpdateCheck.ParseVersion("v1.2.5") != UpdateCheck.ParseVersion("1.2.5.0")) Fail("version v1.2.5 == 1.2.5.0");
            if (UpdateCheck.ParseVersion("v1.3.0-beta") != new Version(1, 3, 0)) Fail("version suffix");
            if (UpdateCheck.ParseVersion("latest") != null) Fail("version garbage");
            const string release = "{\"tag_name\":\"v1.2.6\",\"html_url\":\"https://github.com/kovis/telemost-outlook/releases/tag/v1.2.6\","
                + "\"assets\":[{\"name\":\"notes.txt\",\"size\":10,\"browser_download_url\":\"https://github.com/kovis/telemost-outlook/releases/download/v1.2.6/notes.txt\"},"
                + "{\"name\":\"Vovremya-setup.exe\",\"size\":140288,\"browser_download_url\":\"https://github.com/kovis/telemost-outlook/releases/download/v1.2.6/Vovremya-setup.exe\"}]}";
            UpdateInfo info = UpdateCheck.ParseRelease(release);
            if (info == null) Fail("release not parsed");
            else
            {
                if (info.Version != new Version(1, 2, 6)) Fail("release version");
                if (info.Size != 140288) Fail("release size");
                if (!info.DownloadUrl.EndsWith("/v1.2.6/Vovremya-setup.exe", StringComparison.Ordinal)) Fail("release url");
            }
            const string foreign = "{\"tag_name\":\"v9.9.9\",\"assets\":[{\"name\":\"Vovremya-setup.exe\",\"size\":1,"
                + "\"browser_download_url\":\"https://example.com/Vovremya-setup.exe\"}]}";
            if (UpdateCheck.ParseRelease(foreign) != null) Fail("foreign download host accepted");

            if (_fails > 0)
            {
                Console.WriteLine("FAIL " + _fails);
                Environment.Exit(1);
            }
            Console.WriteLine("OK");
        }

        static void Expect(string want, string got)
        {
            if (!string.Equals(want, got, StringComparison.Ordinal))
                Fail("extract want [" + want + "] got [" + got + "]");
        }

        static void Eq(JoinDecision want, JoinDecision got, string name)
        {
            if (want != got) Fail(name + " want " + want + " got " + got);
        }

        static void Fail(string msg)
        {
            _fails++;
            Console.WriteLine("FAIL " + msg);
        }
    }
}
