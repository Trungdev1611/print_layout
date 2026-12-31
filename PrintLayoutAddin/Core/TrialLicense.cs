#if TRIAL
using System;
using System.Reflection;

namespace PrintLayoutAddin.Core
{
    /// <summary>
    /// Trial build (/p:Trial=true): no license key, works until <see cref="Expiry"/>.
    /// </summary>
    internal static class TrialLicense
    {
        /// <summary>Last usable day (UTC).</summary>
        public static readonly DateTime Expiry = new DateTime(2027, 12, 28);

        public static bool IsExpired => DateTime.UtcNow.Date > Expiry;
    }

    /// <summary>Stands in for FlexiLicense.LicenseClient so the trial never asks for a key.</summary>
    internal static class TrialLicenseClient
    {
        public static object VerifyWithPrompt(string product, Assembly assembly) => null;
        public static object CheckCached(string product, Assembly assembly) => null;
        public static bool HandleResult(object result) => true;
    }
}
#endif
