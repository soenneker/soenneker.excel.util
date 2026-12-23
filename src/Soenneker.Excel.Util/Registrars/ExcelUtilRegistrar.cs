using Soenneker.Utils.File.Registrars;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.DependencyInjection.Extensions;
using Soenneker.Excel.Util.Abstract;

namespace Soenneker.Excel.Util.Registrars;

/// <summary>
/// Provides dependency-injection registrations for <see cref="IExcelUtil"/>.
/// </summary>
public static class ExcelUtilRegistrar
{
    /// <summary>
    /// Adds <see cref="IExcelUtil"/> as a singleton service. <para/>
    /// </summary>
    /// <param name="services">Service collection that receives the registration.</param>
    /// <returns>The same service collection, so additional registrations can be chained.</returns>
    public static IServiceCollection AddExcelUtilAsSingleton(this IServiceCollection services)
    {
        services.AddFileUtilAsSingleton();
        services.TryAddSingleton<IExcelUtil, ExcelUtil>();

        return services;
    }

    /// <summary>
    /// Adds <see cref="IExcelUtil"/> as a scoped service. <para/>
    /// </summary>
    /// <param name="services">Service collection that receives the registration.</param>
    /// <returns>The same service collection, so additional registrations can be chained.</returns>
    public static IServiceCollection AddExcelUtilAsScoped(this IServiceCollection services)
    {
        services.AddFileUtilAsScoped();
        services.TryAddScoped<IExcelUtil, ExcelUtil>();

        return services;
    }
}
