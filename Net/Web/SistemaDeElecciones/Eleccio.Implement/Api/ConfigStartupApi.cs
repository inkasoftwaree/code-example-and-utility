using Eleccion.Implement.Mvc;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Authentication.JwtBearer;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.ResponseCompression;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.FileProviders;
using System;
using System.IO;
using System.IO.Compression;
using System.Linq;

namespace Eleccion.Implement.Api;

public static class ConfigStartupApi
{
    public static void AddApiConfigureServices(this IServiceCollection services, IConfiguration configuration)
    {
        services.AddScoped<ApiFilterAction>();

        services.AddScoped<Authentication>();
        services.AddAuthorization(options =>
        {
            var defaultAuthorizationPolicyBuilder =
                new AuthorizationPolicyBuilder(JwtBearerDefaults.AuthenticationScheme);
            defaultAuthorizationPolicyBuilder = defaultAuthorizationPolicyBuilder.RequireAuthenticatedUser();
            options.DefaultPolicy = defaultAuthorizationPolicyBuilder.Build();
        });

        services.AddAuthentication(options =>
        {
            options.DefaultAuthenticateScheme = JwtBearerDefaults.AuthenticationScheme;
            options.DefaultChallengeScheme = JwtBearerDefaults.AuthenticationScheme;
        }).AddJwtBearer(options =>
            {
                options.RequireHttpsMetadata = false;
                options.SaveToken = true;
                options.TokenValidationParameters = UtilityJwt.TokenParametro(configuration);
                options.EventsType = typeof(Authentication);
            }
        );


        services.Configure<GzipCompressionProviderOptions>(options => options.Level = CompressionLevel.Optimal);
        services.AddResponseCompression(options =>
        {
            options.EnableForHttps = true;
            options.Providers.Add<GzipCompressionProvider>();
            options.MimeTypes = ResponseCompressionDefaults.MimeTypes.Concat(Glo.MimeTypesCompress);
        });

    }

    public static void FolderTemplateShared(this IApplicationBuilder app, IConfiguration configuration)
    {
        app.UseStaticFiles();

        app.UseStaticFiles(new StaticFileOptions
        {
            FileProvider = new PhysicalFileProvider(Path.Combine(
                configuration.GetSection("AppSettings").GetSection("FolderRoot").Value,
                configuration.GetSection("AppSettings").GetSection("FolderResource").Value, "admin", "assetscustom",
                "template")),
            RequestPath = "/template"
        });
    }

    public static void AddApiConfigure(this IApplicationBuilder app, IWebHostEnvironment env)
    {

        app.UseResponseCompression();
        app.UseEndpoints(endpoints => { endpoints.MapControllers(); });

    }
}