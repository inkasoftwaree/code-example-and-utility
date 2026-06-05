using Eleccion.Implement.Http;
using Eleccion.Model;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Builder.Extensions;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.FileProviders;
using Polly;
using Polly.Timeout;
using System.Reflection;
using System.Text;

namespace Eleccion.Implement.Mvc;

public static class ConfigStartupMvc
{
    private static readonly AsyncTimeoutPolicy<HttpResponseMessage> timeout = Policy.TimeoutAsync<HttpResponseMessage>(TimeSpan.FromSeconds(30));

    private static readonly AsyncTimeoutPolicy<HttpResponseMessage> longTimeout = Policy.TimeoutAsync<HttpResponseMessage>(TimeSpan.FromSeconds(60));

    public static void AdminFolderShared(this IApplicationBuilder app, IConfiguration configuration)
    {
        app.UseStaticFiles();
       ;

        //app.Build  builder.WebHost.UseWebRoot("wwwroot");
        //builder.WebHost.UseStaticWebAssets();

    //    FileProvider = new PhysicalFileProvider(
    //       Path.Combine(builder.Environment.ContentRootPath, "MyStaticFiles")),
    //RequestPath = "/StaticFiles"
     

        //app.UseStaticFiles(new StaticFileOptions
        //{
        //    FileProvider = new PhysicalFileProvider(Path.Combine(
        //        configuration.GetSection("AppSettings").GetSection("FolderRoot").Value,
        //        configuration.GetSection("AppSettings").GetSection("FolderResource").Value, "admin", "assets")),
        //    RequestPath = "/assets"
        //});

        //app.UseStaticFiles(new StaticFileOptions
        //{
        //    FileProvider = new PhysicalFileProvider(Path.Combine(
        //        configuration.GetSection("AppSettings").GetSection("FolderRoot").Value,
        //        configuration.GetSection("AppSettings").GetSection("FolderResource").Value, "admin", "assetscustom",
        //        "js")),
        //    RequestPath = "/js"
        //});

        //app.UseStaticFiles(new StaticFileOptions
        //{
        //    FileProvider = new PhysicalFileProvider(Path.Combine(
        //        configuration.GetSection("AppSettings").GetSection("FolderRoot").Value,
        //        configuration.GetSection("AppSettings").GetSection("FolderResource").Value, "admin", "assetscustom",
        //        "image")),
        //    RequestPath = "/image"
        //});

        //app.UseStaticFiles(new StaticFileOptions
        //{
        //    FileProvider = new PhysicalFileProvider(Path.Combine(
        //        configuration.GetSection("AppSettings").GetSection("FolderRoot").Value,
        //        configuration.GetSection("AppSettings").GetSection("FolderResource").Value, "admin", "assetscustom",
        //        "css")),
        //    RequestPath = "/css"
        //});
    }


    public static void AddMvcConfigure(this IApplicationBuilder app)
    {

        app.Use(async (context, next) =>
        {
            await next();

            if (context.Response.StatusCode == 404)
            {
                if (HttpClientUtil.IsAjaxRequest(context))
                {
                    context.Response.ContentType = "application/json";
                    var http = Glo.StatusHttp(404);
                    ProblemDetails Problem = new()
                    {
                        Status = int.Parse(http[0]),
                        Title = http[1],
                        Instance = context.Request.Path,
                        Type = http[2],
                        Detail = "Page not found"
                    };

                    await context.Response.WriteAsync(Problem.Serializa(), Encoding.UTF8);
                }
                else
                {
                    if (context.Response.StatusCode == 404)
                    {
                        context.Request.Path = "/General/Page404";
                        await next();
                    }
                }
            }
        });

        IHttpContextAccessor httpContextAccessor = app.ApplicationServices.GetRequiredService<IHttpContextAccessor>();
        Url2.Configure(httpContextAccessor);        
        ServiceProviderYo.Services = app.ApplicationServices;
    }



    public static ConfigurationModel AddBasicMvcConfigureServices(this IServiceCollection services,IConfiguration configuration)
    {
        ConfigurationModel config = new ConfigurationModel();
        configuration.Bind(config); 
        services.Configure<ConfigurationModel>(options => configuration.Bind(options));

        services.AddMvc().AddRazorOptions(options =>
            {
                options.ViewLocationFormats.Add("/Views/Components/Layout/PageTitle/{0}.cshtml");
            });

        services.AddControllersWithViews();
        services.AddRazorPages();

        services.AddScoped<MvcFilterAction>();

        return config;
    }


    public static void AddMvcConfigureServices(this IServiceCollection services, IConfiguration configuration,string[]? httpTypeClientNames=null)
    {
        ConfigurationModel config = services.AddBasicMvcConfigureServices(configuration);
   
        //services.AddTransient<AuthenticationDelegatingHandler>();

        //services.AddTransient<TokenHandler>();

        string urlServer = ConfigurationModel.GetUrlServer(config); // .GetUrlWebApi("Seguridad",

        //services.AddHttpClient<IHttpClientToken, HttpClientToken>(client =>
        //{
        //    client.BaseAddress = new Uri(string.Concat(urlServer, config.Server.Api.Seguridad.CheckSlashEnd()));
        //    client.DefaultRequestHeaders.Add("Accept", "application/json");
        //}).ConfigurePrimaryHttpMessageHandler(messageHandler =>
        //{
        //    var handler = new HttpClientHandler();

        //    if (handler.SupportsAutomaticDecompression)
        //        handler.AutomaticDecompression = DecompressionMethods.Deflate | DecompressionMethods.GZip;
        //    return handler;
        //}).AddPolicyHandler(request => request.Method == HttpMethod.Get ? timeout : longTimeout);


        //foreach (var httpTypeClientName in httpTypeClientNames)
        //    switch (httpTypeClientName)
        //    {
        //        case "Seguridad":
        //            services.AddHttpClient<IHttpClientSeguridad, HttpClientSeguridad>(x =>
        //            {
        //                x.BaseAddress =
        //                    new Uri(string.Concat(urlServer, config.Server.Api.Seguridad.CheckSlashEnd()));
        //            }).AddHttpClientConfig();
        //            break;
        //        case "Maestro":
        //            services.AddHttpClient<IHttpClientMaestro, HttpClientMaestro>(x =>
        //            {
        //                x.BaseAddress =
        //                    new Uri(string.Concat(urlServer, config.Server.Api.Maestro.CheckSlashEnd()));
        //            }).AddHttpClientConfig();
        //            break;
        //        case "Contabilidad":
        //            services.AddHttpClient<IHttpClientContabilidad, HttpClientContabilidad>(x =>
        //            {
        //                x.BaseAddress =
        //                    new Uri(string.Concat(urlServer, config.Server.Api.Contabilidad.CheckSlashEnd()));
        //            }).AddHttpClientConfig();
        //            break;
        //        case "Empresa":
        //            services.AddHttpClient<IHttpClientEmpresa, HttpClientEmpresa>(x =>
        //            {
        //                x.BaseAddress =
        //                    new Uri(string.Concat(urlServer, config.Server.Api.Empresa.CheckSlashEnd()));
        //            }).AddHttpClientConfig();
        //            break;
        //        case "Matricula":
        //            services.AddHttpClient<IHttpClientMatricula, HttpClientMatricula>(x =>
        //            {
        //                x.BaseAddress =
        //                    new Uri(string.Concat(urlServer, config.Server.Api.Matricula.CheckSlashEnd()));
        //            }).AddHttpClientConfig();
        //            break;
        //        case "Condominio":
        //            services.AddHttpClient<IHttpClientCondominio, HttpClientCondominio>(x =>
        //            {
        //                x.BaseAddress =
        //                    new Uri(string.Concat(urlServer, config.Server.Api.Condominio.CheckSlashEnd()));
        //            }).AddHttpClientConfig();
        //            break;
        //        case "Facturacion":
        //            services.AddHttpClient<IHttpClientFacturacion, HttpClientFacturacion>(x =>
        //            {
        //                x.BaseAddress =
        //                    new Uri(string.Concat(urlServer, config.Server.Api.Facturacion.CheckSlashEnd()));
        //            }).AddHttpClientConfig();
        //            break;
        //        case "Inventario":
        //            services.AddHttpClient<IHttpClientInventario, HttpClientInventario>(x =>
        //            {
        //                x.BaseAddress =
        //                    new Uri(string.Concat(urlServer, config.Server.Api.Inventario.CheckSlashEnd()));
        //            }).AddHttpClientConfig();
        //            break;
        //        case "Urbano":
        //            services.AddHttpClient<IHttpClientUrbano, HttpClientUrbano>(x =>
        //            {
        //                x.BaseAddress = new Uri(string.Concat(urlServer, config.Server.Api.Urbano.CheckSlashEnd()));
        //            }).AddHttpClientConfig();
        //            break;
        //        case "Soporte":
        //            services.AddHttpClient<IHttpClientSoporte, HttpClientSoporte>(x =>
        //            {
        //                x.BaseAddress =
        //                    new Uri(string.Concat(urlServer, config.Server.Api.Soporte.CheckSlashEnd()));
        //            }).AddHttpClientConfig();
        //            break;
        //    }

        //services.AddTransient<IEmailSender, EmailSender>();
        //services.Configure<EmailSenderModel>(configuration.GetSection("EmailSenderOptions"));

    }
}