
using Eleccion.Utility.Global;

namespace Eleccion.Model;

public class ConfigurationModel
{
    public int CoEmpresa { get; set; }
    public int CoModulo { get; set; }
    public SettingsModel? AppSettings { get; set; }
    public ServerModel? Server { get; set; }

    public EmailSenderModel? EmailSender { get; set; }


    public static string GetUrlServer(ConfigurationModel config)
    {
        return string.Concat(config.Server.IsHttps ? "https://" : "http://", config.Server.Name.CheckSlashEnd());
    }


}

public class SettingsModel
{
    public string FolderRoot { get; set; }
    public string FolderTemporary { get; set; }
    public string FolderDocument { get; set; }
    public string FolderResource { get; set; }
}

public class ServerModel
{
    public string? Name { get; set; }
    public bool IsHttps { get; set; }
}

public class EmailSenderModel
{
    public int? Port { get; set; }
    public string? Email { get; set; }
    public string? Password { get; set; }
    public bool? EnableSsl { get; set; }
    public string? Host { get; set; }
}