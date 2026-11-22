using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

internal sealed class Respaldo
{
    internal const string FormatoFecha = "yyyyMMdd-HHmmss-fff";
    internal readonly string Id;
    internal readonly string Ruta;
    internal readonly string[] Carpetas;

    internal Respaldo(string ruta, string[] carpetas)
    {
        Ruta = ruta;
        Id = Path.GetFileName(ruta);
        Carpetas = carpetas;
    }

    public override string ToString()
    {
        DateTime fecha = DateTime.ParseExact(Id.Substring(0, 19), FormatoFecha, CultureInfo.InvariantCulture,
            DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal);
        return fecha.ToLocalTime().ToString("dd/MM/yyyy HH:mm:ss") + " · " + String.Join(", ", Carpetas);
    }
}

internal sealed class Motor
{
    internal static readonly string[] Nombres = { "OneAuth", "IdentityCache" };
    readonly string perfil;
    readonly string microsoft;
    internal readonly string Respaldos;

    internal Motor(string localAppData)
    {
        if (String.IsNullOrWhiteSpace(localAppData) || !Path.IsPathRooted(localAppData))
            throw new ArgumentException("No se pudo localizar el perfil de Windows.");
        perfil = Path.GetFullPath(localAppData);
        microsoft = Path.Combine(perfil, "Microsoft");
        Respaldos = Path.Combine(microsoft, "ReparadorOutlook365");
    }

    static bool EsCarpetaNormal(string ruta)
    {
        FileAttributes atributos;
        try { atributos = File.GetAttributes(ruta); }
        catch (FileNotFoundException) { return false; }
        catch (DirectoryNotFoundException) { return false; }

        if ((atributos & FileAttributes.Directory) == 0 || (atributos & FileAttributes.ReparsePoint) != 0)
            throw new IOException("La ruta no es una carpeta normal: " + ruta);
        return true;
    }

    internal string[] Detectar()
    {
        if (!EsCarpetaNormal(perfil)) throw new IOException("El perfil local de Windows no está disponible.");
        if (!EsCarpetaNormal(microsoft)) return new string[0];
        return Nombres.Where(nombre => EsCarpetaNormal(Path.Combine(microsoft, nombre))).ToArray();
    }

    internal Respaldo[] Listar()
    {
        if (!EsCarpetaNormal(perfil) || !EsCarpetaNormal(microsoft) || !EsCarpetaNormal(Respaldos)) return new Respaldo[0];

        var copias = new List<Respaldo>();
        foreach (string ruta in Directory.EnumerateDirectories(Respaldos))
        {
            string id = Path.GetFileName(ruta);
            DateTime fecha;
            if (!Regex.IsMatch(id, @"^\d{8}-\d{6}-\d{3}_[0-9a-f]{8}$") ||
                !DateTime.TryParseExact(id.Substring(0, 19), Respaldo.FormatoFecha, CultureInfo.InvariantCulture,
                    DateTimeStyles.None, out fecha) ||
                (File.GetAttributes(ruta) & FileAttributes.ReparsePoint) != 0) continue;

            string[] carpetas = Nombres.Where(nombre =>
            {
                string entrada = Path.Combine(ruta, nombre);
                return Directory.Exists(entrada) && (File.GetAttributes(entrada) & FileAttributes.ReparsePoint) == 0;
            }).ToArray();

            if (carpetas.Length > 0) copias.Add(new Respaldo(ruta, carpetas));
        }
        return copias.OrderByDescending(copia => copia.Id, StringComparer.Ordinal).ToArray();
    }

    string RutaDeNuevoRespaldo()
    {
        if (!EsCarpetaNormal(Respaldos)) Directory.CreateDirectory(Respaldos);
        string id = DateTime.UtcNow.ToString(Respaldo.FormatoFecha, CultureInfo.InvariantCulture) +
            "_" + Guid.NewGuid().ToString("N").Substring(0, 8);
        return Path.Combine(Respaldos, id);
    }

    string CrearRespaldo()
    {
        string ruta = RutaDeNuevoRespaldo();
        Directory.CreateDirectory(ruta);
        return ruta;
    }

    internal Respaldo CrearCopia()
    {
        string[] carpetas = Detectar();
        if (carpetas.Length == 0)
            throw new InvalidOperationException("No hay carpetas de inicio de sesión para copiar.");

        string destino = RutaDeNuevoRespaldo();
        string temporal = Path.Combine(Respaldos, ".temporal-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(temporal);
        try
        {
            foreach (string nombre in carpetas)
                CopiarCarpeta(Path.Combine(microsoft, nombre), Path.Combine(temporal, nombre));

            Directory.Move(temporal, destino);
        }
        catch
        {
            try
            {
                if (Path.GetDirectoryName(Path.GetFullPath(temporal)) == Respaldos && EsCarpetaNormal(temporal))
                    Directory.Delete(temporal, true);
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
            throw;
        }
        return new Respaldo(destino, carpetas);
    }

    static void CopiarCarpeta(string origen, string destino)
    {
        if (!EsCarpetaNormal(origen)) throw new IOException("La carpeta de inicio de sesión cambió mientras se copiaba.");
        Directory.CreateDirectory(destino);
        foreach (string entrada in Directory.EnumerateFileSystemEntries(origen))
        {
            FileAttributes atributos = File.GetAttributes(entrada);
            if ((atributos & FileAttributes.ReparsePoint) != 0)
                throw new IOException("La caché contiene un enlace o punto de montaje que no se puede copiar.");

            string objetivo = Path.Combine(destino, Path.GetFileName(entrada));
            if ((atributos & FileAttributes.Directory) != 0)
            {
                CopiarCarpeta(entrada, objetivo);
            }
            else
            {
                using (var lector = File.Open(entrada, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (var escritor = File.Open(objetivo, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    lector.CopyTo(escritor);
            }
        }
    }

    internal Respaldo Reparar()
    {
        string[] carpetas = Detectar();
        if (carpetas.Length == 0) throw new InvalidOperationException("Windows todavía no ha creado las carpetas de inicio de sesión.");
        string ruta = CrearRespaldo();
        var movimientos = carpetas.Select(nombre => new Movimiento(microsoft, ruta, nombre));
        Mover(movimientos);
        return new Respaldo(ruta, carpetas);
    }

    internal Respaldo Restaurar(string id)
    {
        string[] activas = Detectar();
        Respaldo elegido = Listar().FirstOrDefault(copia => copia.Id == id);
        if (elegido == null) throw new InvalidOperationException("Selecciona un respaldo disponible.");

        string[] conservar = elegido.Carpetas.Intersect(activas).ToArray();
        var movimientos = new List<Movimiento>();
        Respaldo reemplazo = null;
        if (conservar.Length > 0)
        {
            string ruta = CrearRespaldo();
            reemplazo = new Respaldo(ruta, conservar);
            movimientos.AddRange(conservar.Select(nombre => new Movimiento(microsoft, ruta, nombre)));
        }
        movimientos.AddRange(elegido.Carpetas.Select(nombre => new Movimiento(elegido.Ruta, microsoft, nombre)));
        Mover(movimientos);
        return reemplazo;
    }

    sealed class Movimiento
    {
        internal readonly string Origen;
        internal readonly string Destino;

        internal Movimiento(string origen, string destino, string nombre)
        {
            Origen = Path.Combine(origen, nombre);
            Destino = Path.Combine(destino, nombre);
        }
    }

    static void Mover(IEnumerable<Movimiento> plan)
    {
        var hechos = new Stack<Movimiento>();
        try
        {
            foreach (Movimiento paso in plan)
            {
                if (!EsCarpetaNormal(Path.GetDirectoryName(paso.Origen)) ||
                    !EsCarpetaNormal(Path.GetDirectoryName(paso.Destino)) ||
                    !EsCarpetaNormal(paso.Origen) || EsCarpetaNormal(paso.Destino))
                    throw new IOException("Las carpetas cambiaron mientras se aplicaba la operación.");
                Directory.Move(paso.Origen, paso.Destino);
                hechos.Push(paso);
            }
        }
        catch (Exception error)
        {
            var pendientes = new List<string>();
            foreach (Movimiento paso in hechos)
            {
                try { Directory.Move(paso.Destino, paso.Origen); }
                catch (IOException) { pendientes.Add(paso.Destino); }
                catch (UnauthorizedAccessException) { pendientes.Add(paso.Destino); }
            }
            if (pendientes.Count > 0)
                throw new IOException("La operación quedó incompleta. Las carpetas desplazadas siguen en:" +
                    Environment.NewLine + String.Join(Environment.NewLine, pendientes.ToArray()) +
                    Environment.NewLine + Environment.NewLine + error.Message, error);

            throw new IOException("Windows impidió completar el cambio. Si hay aplicaciones usando la caché, ciérralas y vuelve a intentarlo." +
                Environment.NewLine + Environment.NewLine + error.Message, error);
        }
    }
}
