using System;
using NoteRAG.App;

internal static class ConfiguredChatServiceCheck
{
    public static int Main()
    {
        AppSettings settings = new SettingsStore().Load();
        if (!settings.UseOllama && string.IsNullOrEmpty(settings.LlmApiKey))
        {
            Console.WriteLine("CHAT_SERVICE=SKIPPED (no configured chat credential)");
            return 2;
        }

        WeknoraClient client = new WeknoraClient(settings);
        TestResult result = client.TestConnection(settings.LlmApiBase, settings.LlmApiKey,
            settings.ChatModel);
        Console.WriteLine("CHAT_SERVICE=" + result.Kind);
        Console.WriteLine("CHAT_SERVICE_MESSAGE=" + result.Message);
        return result.Ok ? 0 : 1;
    }
}
