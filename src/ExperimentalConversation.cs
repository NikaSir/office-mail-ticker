using System;
using System.Security;

namespace OutlookMailTicker
{
    // Explicit tester opt-in. This feature switch is not an authorization boundary.
    internal static class ExperimentalConversation
    {
        internal const string Variable = "OFFICE_MAIL_TICKER_EXPERIMENTAL_CONVERSATION";

        internal static bool IsEnabled
        {
            get
            {
                try
                {
                    string value = Environment.GetEnvironmentVariable(Variable);
                    if (value == null)
                        value = Environment.GetEnvironmentVariable(Variable, EnvironmentVariableTarget.User);
                    return Allows(value);
                }
                catch (SecurityException) { return false; }
                catch (UnauthorizedAccessException) { return false; }
            }
        }

        internal static bool Allows(string value)
        {
            return string.Equals(value, "1", StringComparison.Ordinal);
        }
    }
}
