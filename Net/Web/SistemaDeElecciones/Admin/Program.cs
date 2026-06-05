using Eleccion.Implement;
using Eleccion.Implement.Api;
using Eleccion.Implement.Mvc;
using Eleccion.Model;

WebApplicationBuilder builder = WebApplication.CreateBuilder(args);

IConfiguration configuration = builder.Configuration;
IWebHostEnvironment environment = builder.Environment;

ConfigurationModel config = new ConfigurationModel();
configuration.Bind(config);
builder.Services.Configure<ConfigurationModel>(options => configuration.Bind(options));

builder.Services.AddMvcAndApiConfigureServices();
builder.Services.AddMvcConfigureServices(configuration);
builder.Services.AddApiConfigureServices(configuration);

WebApplication app = builder.Build();

app.AddMvcAndApiConfigure(builder.Environment);

app.AddMvcConfigure();
app.AddApiConfigure(builder.Environment);

app.AdminFolderShared(configuration);


app.MapControllerRoute(name: "default", pattern: "{controller=Account}/{action=Login}/{id?}", defaults: new { controller = "Account", action = "Login" });
app.MapControllerRoute(name: "areas", pattern: "{area:exists}/{controller}/{action}/{id?}", defaults: new { action = "Index" });
app.MapAreaControllerRoute(name: "EleccionRuta", "Eleccion", pattern: "{controller}/{action}/{id?}");
app.MapControllers();
app.MapRazorPages();

app.Run();

