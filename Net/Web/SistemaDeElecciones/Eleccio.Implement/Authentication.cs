using Eleccion.Implement.Mvc;
using Eleccion.Model.Eleccion;
using Eleccion.Model.Seguridad;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Authentication.JwtBearer;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Primitives;
using Microsoft.IdentityModel.Tokens;
using System;
using System.Collections.Generic;
using System.IdentityModel.Tokens.Jwt;
using System.Linq;
using System.Net;
using System.Security.Claims;
using System.Text;
using System.Threading.Tasks;

namespace Eleccion.Implement;

public class Authentication : JwtBearerEvents
{
    private bool GetPermiso(UsuarioModel c, string NoControlador, string NoAccion)
    {
        return true;
        //List<ModuloUsuarioModel> ModuloUsuarioCol = _moduloUsuarioService.GetAllPersona(new ModuloUsuarioModel() { CoEmpresa = c.CoEmpresa, CoPersona = c.CoPersona }).ToList();
        //foreach (ModuloUsuarioModel ModuloUsuario in ModuloUsuarioCol)
        //{
        //    List<ServicioWebModel> ServicioWebCol = _paginaService.GetAllServicioWeb(new ServicioWebModel() { CoEmpresa = ModuloUsuario.CoEmpresa, CoModulo = ModuloUsuario.CoModulo, CoPersona = ModuloUsuario.CoPersona }).ToList();
        //    ServicioWebModel TmpServicioWeb = ServicioWebCol.Find(x => x.NoControlador.Minuscula() == NoControlador && x.NoAccion.Minuscula() == NoAccion);
        //    if (TmpServicioWeb != null)
        //    {
        //        return true;
        //    }
        //}    
        //return false;
    }


    public override Task TokenValidated(TokenValidatedContext context)
    {
        StringValues? HeaderValues = null;

        if (!UtilityJwt.TokenNoExpiro(context.SecurityToken.ValidTo, context.SecurityToken.ValidFrom))
        {
            context.Fail("Token Expiro.");
            context.HttpContext.Response.StatusCode = (int)HttpStatusCode.Unauthorized;
            return Task.CompletedTask;
        }

        var Identidad = context.Principal;

        //context.HttpContext.User = context.HttpContext.User

        UsuarioModel Usuario = new UsuarioModel();

        var rv = context.Request.RouteValues;
        object? TxArea, TxControlador, TxAccion;
        rv.TryGetValue("area", out TxArea);
        rv.TryGetValue("controller", out TxControlador);
        rv.TryGetValue("action", out TxAccion);


        if (GetPermiso(Usuario, TxControlador.Minuscula(), TxAccion.Minuscula()) == false)
        {
            context.Fail("El usuario no tiene permiso a esta opción.");
            context.HttpContext.Response.StatusCode = (int)HttpStatusCode.Unauthorized;
            return Task.CompletedTask;
            //throw new SecurityTokenException("El usuario no tiene permiso a esta opción");
        }


        //context.HttpContext.Session.SesionSet(EnuCommon.GLOBAL_NAME_SESSION_CREDENTIAL, Usuario);
        //Glo.CacheSet("Usuario", StrUsuario);


        //context.HttpContext.Items.Add("Usuario", GlobalSession);
        return Task.CompletedTask;
    }

    public override Task Challenge(JwtBearerChallengeContext context)
    {
        //context.Error = "pepe";
        //context.ErrorDescription = context.AuthenticateFailure.Message;
        //context.ErrorUri = "pepeSDADADADuRIIIIII";
        return Task.CompletedTask;
    }


    //public virtual Task AuthenticationFailed(AuthenticationFailedContext context);        
    public override Task Forbidden(ForbiddenContext context)
    {
        return Task.CompletedTask;
    }

    public override Task MessageReceived(MessageReceivedContext context)
    {
        return Task.CompletedTask;
    }
    //public override Task TokenValidated(TokenValidatedContext context);

    public override Task AuthenticationFailed(AuthenticationFailedContext context)
    {
        return Task.CompletedTask;
    }
}

//public class JwtModel
//{
//    public string Key { get; set; }
//    public string Audience { get; set; }
//    public int Duracion { get; set; }

//}
public static class UtilityJwt
{
    private static IList<Claim> GetClaim(UsuarioModel c)
    {
        return new List<Claim>
        {           
            new("IdUsuario", c.IdUsuario.Text())
            
        };
    }

    public static GlobalCredentialTokenModel GenerateToken(UsuarioModel c)
    {
        //Authorization
        var SecretKey = Encoding.ASCII.GetBytes(ServiceProviderYo.Configuration.GetSection("JwtBearerTokenSettings")
            .GetSection("SecretKey").Value);
        var securityKey = new SymmetricSecurityKey(SecretKey);
        var signingCredentials = new SigningCredentials(securityKey, SecurityAlgorithms.HmacSha256);

        var claimsIdentity = new ClaimsIdentity(GetClaim(c));
        // create token to the user
        var tokenHandler = new JwtSecurityTokenHandler();
        var NuDuration = double.Parse(ServiceProviderYo.Configuration.GetSection("JwtBearerTokenSettings")
            .GetSection("ExpiryTimeInMinute").Value);
        var jwtSecurityToken = tokenHandler.CreateJwtSecurityToken(
            //audience: "http://localhost",
            //issuer: "http://localhost",
            subject: claimsIdentity,
            issuedAt: DateTime.UtcNow,
            notBefore: DateTime.UtcNow,
            expires: DateTime.UtcNow.AddMinutes(NuDuration),
            signingCredentials: signingCredentials
        );

        var TokenModel = new GlobalCredentialTokenModel();
        var guid = Guid.NewGuid();


        TokenModel.NoRefresh = guid.ToString().Replace("-", "");
        TokenModel.FeExpiration =
            long.Parse(jwtSecurityToken.Claims.First(claim => claim.Type == "exp").Value); //Fecha de expedición
        TokenModel.FeIssued =
            long.Parse(jwtSecurityToken.Claims.First(claim => claim.Type == "iat").Value); //Fecha de emisión
        TokenModel.NoToken = tokenHandler.WriteToken(jwtSecurityToken);

        //JwtSecurityToken secToken = new JwtSecurityToken(header, payload);
        //var jwtToken = new JwtSecurityToken(token);


        //string FeIngreso = jwtSecurityToken.Claims.First(claim => claim.Type == "iat").Value;


        return TokenModel;
    }

    public static bool TokenNoExpiro(DateTime? To, DateTime? From)
    {
        //DateTime DateUtc = DateTime.UtcNow.AddMinutes(3);
        var DateUtcNow = DateTime.UtcNow;
        var valid = false;
        if (To.HasValue && DateUtcNow < To && From.HasValue && DateUtcNow > From) valid = true;

        //var hasExpired = To < DateTime.UtcNow;
        return valid;
    }

    public static TokenValidationParameters TokenParametro(IConfiguration configuration)
    {
        var SecretKey = Encoding.ASCII.GetBytes(configuration.GetSection("JwtBearerTokenSettings")
            .GetSection("SecretKey").Value);

        var securityKey = new SymmetricSecurityKey(SecretKey);
        var validationParameters = new TokenValidationParameters
        {
            ValidateAudience = false,
            ValidateIssuer = false,
            ValidateLifetime = false,
            ValidateActor = false,
            ValidateTokenReplay = false,
            ValidateIssuerSigningKey = true,
            IssuerSigningKey = securityKey,
            ClockSkew = TimeSpan.Zero
        };
        return validationParameters;
    }
  
}