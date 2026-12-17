using System;
using System.Diagnostics;
using System.Drawing;
using System.Reflection;
using System.Security.Principal;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Collections.Generic;

[assembly: AssemblyTitle("Reparador Outlook365")]
[assembly: AssemblyProduct("Reparador Outlook365")]
[assembly: AssemblyDescription("Reparación local de la caché de inicio de sesión de Outlook")]
[assembly: AssemblyVersion("1.2026.12.17")]
[assembly: AssemblyFileVersion("1.2026.12.17")]
[assembly: AssemblyInformationalVersion("1.2026.12.17.2")]

internal static class Programa
{
    [STAThread]
    static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        try
        {
            using (WindowsIdentity usuario = WindowsIdentity.GetCurrent())
            using (var instancia = new Mutex(false, @"Global\ReparadorOutlook365-" + usuario.User.Value))
            {
                bool adquirido;
                try { adquirido = instancia.WaitOne(0); }
                catch (AbandonedMutexException) { adquirido = true; }
                if (!adquirido)
                {
                    MessageBox.Show("La herramienta ya está abierta para este usuario.", "Reparador Outlook365");
                    return;
                }
                try
                {
                    string perfil = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                    using (var ventana = new Ventana(new Motor(perfil))) Application.Run(ventana);
                }
                finally { instancia.ReleaseMutex(); }
            }
        }
        catch (Exception error)
        {
            MessageBox.Show(error.Message, "Reparador Outlook365", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}

internal sealed class Ventana : Form
{
    readonly Motor motor;
    readonly Label estado = new Label { AutoSize = true, Dock = DockStyle.Top };
    readonly TextBox detalle = new TextBox { Multiline = true, ReadOnly = true, Dock = DockStyle.Fill, ScrollBars = ScrollBars.Vertical };
    readonly ComboBox copias = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Top };
    readonly FlowLayoutPanel acciones = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Top };
    readonly Button reparar = new Button { Text = "Reparar inicio de sesión", AutoSize = true };
    readonly Button crearCopia = new Button { Text = "Crear copia de seguridad", AutoSize = true };
    readonly Button restaurar = new Button { Text = "Restaurar respaldo", AutoSize = true, Enabled = false };
    bool copiando;

    internal Ventana(Motor motor)
    {
        this.motor = motor;
        Text = "Reparador Outlook365";
        StartPosition = FormStartPosition.CenterScreen;
        ClientSize = new Size(630, 514);
        MinimumSize = new Size(520, 490);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 10);
        BackColor = Color.FromArgb(246, 248, 251);
        ForeColor = Color.FromArgb(28, 44, 63);

        var cuerpo = new TableLayoutPanel { ColumnCount = 1, RowCount = 9, Padding = new Padding(25, 21, 25, 20), Dock = DockStyle.Fill };
        for (int fila = 0; fila < 9; fila++)
            cuerpo.RowStyles.Add(fila == 7 ? new RowStyle(SizeType.Percent, 100) : new RowStyle(SizeType.AutoSize));
        Controls.Add(cuerpo);
        cuerpo.Controls.Add(new Label { Text = Text, Font = new Font(Font.FontFamily, 19, FontStyle.Bold), AutoSize = true }, 0, 0);
        cuerpo.Controls.Add(new Label
        {
            Text = "Inicio de sesión de Outlook · 1200 / 657rx / 80090016 / CAA50021",
            AutoSize = true,
            Margin = new Padding(3, 2, 3, 14)
        }, 0, 1);
        estado.Margin = new Padding(3, 3, 3, 8);
        cuerpo.Controls.Add(estado, 0, 2);
        var diagnostico = new Button { Text = "Diagnosticar", AutoSize = true };
        acciones.Controls.Add(diagnostico);
        acciones.Controls.Add(crearCopia);
        acciones.Controls.Add(reparar);
        cuerpo.Controls.Add(acciones, 0, 3);
        cuerpo.Controls.Add(new Label
        {
            Text = "Respaldo para restaurar", AutoSize = true, Margin = new Padding(3, 13, 3, 2)
        }, 0, 4);
        cuerpo.Controls.Add(copias, 0, 5);
        restaurar.Margin = new Padding(3, 5, 3, 12);
        var opciones = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Top, Margin = Padding.Empty };
        var office = new Button { Text = "Error CAA50021…", AutoSize = true, Margin = restaurar.Margin };
        opciones.Controls.Add(restaurar);
        opciones.Controls.Add(office);
        cuerpo.Controls.Add(opciones, 0, 6);
        office.Click += delegate
        {
            Ejecutar(delegate
            {
                using (var dialogo = new AsistenteOffice(CredencialOffice.Listar, CredencialOffice.Quitar, ComprobarAplicaciones))
                    dialogo.ShowDialog(this);
            });
        };
        acciones.EnabledChanged += delegate { office.Enabled = acciones.Enabled; };
        cuerpo.Controls.Add(detalle, 0, 7);
        var soporte = new LinkLabel { Text = "Ayuda de Microsoft para problemas de autenticación", AutoSize = true, Margin = new Padding(3, 8, 3, 0) };
        var pie = new TableLayoutPanel { ColumnCount = 2, RowCount = 1, Dock = DockStyle.Top, AutoSize = true, Margin = Padding.Empty };
        pie.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        pie.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        pie.Controls.Add(soporte, 0, 0);
        pie.Controls.Add(new Label
        {
            Text = "v" + Application.ProductVersion,
            AccessibleName = "Versión " + Application.ProductVersion,
            AutoSize = true, Anchor = AnchorStyles.Bottom | AnchorStyles.Right,
            ForeColor = Color.FromArgb(78, 94, 112), Margin = new Padding(10, 8, 3, 0)
        }, 1, 0);
        cuerpo.Controls.Add(pie, 0, 8);

        diagnostico.Click += delegate { Ejecutar(Actualizar); };
        crearCopia.Click += async delegate { await CrearCopia(); };
        reparar.Click += delegate { Ejecutar(Reparar); };
        restaurar.Click += delegate { Ejecutar(Restaurar); };
        copias.SelectedIndexChanged += delegate { restaurar.Enabled = copias.SelectedItem is Respaldo; };
        soporte.LinkClicked += delegate
        {
            Ejecutar(() => Process.Start(new ProcessStartInfo(
                "https://learn.microsoft.com/es-es/troubleshoot/microsoft-365/admin/authentication/automatic-authentication-fails")
                { UseShellExecute = true }));
        };
        Shown += delegate { Ejecutar(Actualizar); };
        FormClosing += (s, e) =>
        {
            if (copiando && e.CloseReason == CloseReason.UserClosing) e.Cancel = true;
        };
    }

    void Ejecutar(Action accion)
    {
        try { accion(); }
        catch (Exception error)
        {
            detalle.Text = error.Message;
            MessageBox.Show(this, error.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    void Actualizar()
    {
        string[] carpetas = motor.Detectar();
        string[] abiertas = AplicacionesAbiertas();
        estado.Text = carpetas.Length == 0 ? "Cachés detectadas: ninguna" : "Cachés detectadas: " + String.Join(", ", carpetas);
        reparar.Enabled = carpetas.Length > 0;
        crearCopia.Enabled = carpetas.Length > 0;

        copias.Items.Clear();
        copias.Items.AddRange(motor.Listar());
        restaurar.Enabled = copias.Items.Count > 0;
        if (restaurar.Enabled) copias.SelectedIndex = 0;

        detalle.Text = abiertas.Length == 0
            ? "Puedes reparar la caché local si Outlook tiene problemas de inicio de sesión."
            : "Cierra estas aplicaciones antes de reparar o restaurar: " + String.Join(", ", abiertas) + ".";
    }

    async Task CrearCopia()
    {
        try { ComprobarAplicaciones(); }
        catch (InvalidOperationException error)
        {
            detalle.Text = error.Message;
            return;
        }

        copiando = true;
        acciones.Enabled = false;
        copias.Enabled = false;
        restaurar.Enabled = false;
        detalle.Text = "Creando la copia de seguridad…";
        try
        {
            Respaldo copia = await Task.Run(() => motor.CrearCopia());
            Actualizar();
            detalle.Text = "Copia de seguridad creada en:\r\n" + copia.Ruta;
        }
        catch (Exception error)
        {
            detalle.Text = "No se pudo crear la copia de seguridad.\r\n\r\n" + error.Message;
        }
        finally
        {
            copiando = false;
            acciones.Enabled = true;
            copias.Enabled = true;
            restaurar.Enabled = copias.SelectedItem is Respaldo;
        }
    }

    void Reparar()
    {
        if (!Confirmar("Se guardarán las cachés de inicio de sesión del usuario actual en un respaldo local. " +
            "Puede que Outlook y otras aplicaciones de Microsoft te pidan iniciar sesión de nuevo.\r\n\r\n¿Aplicar la reparación?")) return;
        ComprobarAplicaciones();
        Respaldo nuevo = motor.Reparar();
        Actualizar();
        detalle.Text = "Caché apartada: " + String.Join(", ", nuevo.Carpetas) +
            ".\r\nReinicia Windows, abre Outlook e inicia sesión.\r\n\r\nRespaldo local:\r\n" + nuevo.Ruta;
    }

    void Restaurar()
    {
        var elegido = copias.SelectedItem as Respaldo;
        if (elegido == null) return;
        if (!Confirmar("Se restaurará el respaldo seleccionado. Si Windows ya creó una caché nueva, " +
            "se guardará en otro respaldo.\r\n\r\n¿Continuar?")) return;
        ComprobarAplicaciones();
        Respaldo reemplazo = motor.Restaurar(elegido.Id);
        Actualizar();
        detalle.Text = "Respaldo restaurado. Reinicia Windows antes de abrir Outlook.";
        if (reemplazo != null) detalle.AppendText("\r\n\r\nLa caché anterior a la restauración quedó guardada en:\r\n" + reemplazo.Ruta);
    }

    bool Confirmar(string mensaje)
    {
        return MessageBox.Show(this, mensaje, Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question,
            MessageBoxDefaultButton.Button2) == DialogResult.Yes;
    }

    static void ComprobarAplicaciones()
    {
        string[] abiertas = AplicacionesAbiertas();
        if (abiertas.Length > 0)
            throw new InvalidOperationException("Cierra primero estas aplicaciones: " + String.Join(", ", abiertas) + ".");
    }

    static string[] AplicacionesAbiertas()
    {
        var nombres = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "OUTLOOK", "Outlook" }, { "olk", "Nuevo Outlook" }, { "WINWORD", "Word" }, { "EXCEL", "Excel" },
            { "POWERPNT", "PowerPoint" }, { "ONENOTE", "OneNote" }, { "MSACCESS", "Access" }, { "MSPUB", "Publisher" },
            { "VISIO", "Visio" }, { "WINPROJ", "Project" }, { "Teams", "Teams" }, { "ms-teams", "Teams" }
        };
        var abiertas = new SortedSet<string>();
        int sesion;
        using (Process actual = Process.GetCurrentProcess()) sesion = actual.SessionId;
        foreach (Process proceso in Process.GetProcesses())
        {
            using (proceso)
            {
                try
                {
                    string nombre;
                    if (nombres.TryGetValue(proceso.ProcessName, out nombre) && proceso.SessionId == sesion)
                        abiertas.Add(nombre);
                }
                catch (InvalidOperationException) { }
                catch (System.ComponentModel.Win32Exception) { }
            }
        }
        var resultado = new string[abiertas.Count];
        abiertas.CopyTo(resultado);
        return resultado;
    }
}
