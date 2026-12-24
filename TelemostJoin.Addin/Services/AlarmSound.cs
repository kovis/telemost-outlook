using System;
using System.IO;
using System.Media;

namespace TelemostJoin.Addin.Services
{
    /// <summary>
    /// Short alarm burst. A two-minute siren gets switched off; a repeated
    /// Windows alarm is what people actually notice.
    /// </summary>
    public static class AlarmSound
    {
        static readonly string[] Candidates = new string[]
        {
            @"C:\Windows\Media\Alarm01.wav",
            @"C:\Windows\Media\Alarm10.wav",
            @"C:\Windows\Media\Windows Notify.wav",
            @"C:\Windows\Media\notify.wav"
        };
        static SoundPlayer _player;

        /// <summary>
        /// Plays the burst unless the microphone is in use: on a call the alarm
        /// would reach everyone else through the user's microphone.
        /// </summary>
        /// <returns>False when the sound was skipped because of a call.</returns>
        public static bool TryPlayBurst()
        {
            if (MicrophoneUse.InUse()) return false;
            PlayBurst();
            return true;
        }

        public static void PlayBurst()
        {
            try
            {
                string path = FindWav();
                if (path == null)
                {
                    SystemSounds.Exclamation.Play();
                    return;
                }
                if (_player == null) _player = new SoundPlayer(path);
                _player.SoundLocation = path;
                _player.Play();
            }
            catch
            {
                try { SystemSounds.Exclamation.Play(); } catch { }
            }
        }

        static string FindWav()
        {
            for (int i = 0; i < Candidates.Length; i++)
            {
                if (File.Exists(Candidates[i])) return Candidates[i];
            }
            return null;
        }
    }
}
