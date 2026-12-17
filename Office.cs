using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

internal sealed class CredencialOffice
{
    const string Prefijo = "MicrosoftOffice16";
    const uint Generica = 1;
    internal readonly string Destino, Usuario;
    readonly long fecha;

    internal CredencialOffice(string destino, string usuario, long fecha)
    {
        Destino = destino;
        Usuario = usuario ?? "";
        this.fecha = fecha;
    }

    public override string ToString()
    {
        return (Usuario.Length == 0 ? "Sin usuario indicado" : Usuario) + "  ·  " + Destino;
    }

    // CREDENTIALW. Los punteros a secretos y atributos no se desreferencian.
    [StructLayout(LayoutKind.Sequential)]
    struct Entrada
    {
        internal uint Flags, Tipo;
        internal IntPtr Destino, Comentario;
        internal System.Runtime.InteropServices.ComTypes.FILETIME Fecha;
        internal uint Tamano;
        internal IntPtr Datos;
        internal uint Persistencia, Cantidad;
        internal IntPtr Atributos, Alias, Usuario;
    }

    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
    static extern bool CredEnumerateW(string filtro, uint flags, out int cantidad, out IntPtr lista);
    [DllImport("advapi32.dll", ExactSpelling = true)]
    static extern void CredFree(IntPtr lista);
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
    static extern bool CredDeleteW(string destino, uint tipo, uint flags);

    internal static bool Admitida(string nombre, uint tipo)
    {
        return tipo == Generica && !String.IsNullOrEmpty(nombre) &&
            nombre.StartsWith(Prefijo, StringComparison.OrdinalIgnoreCase) &&
            (nombre.Length == Prefijo.Length || !Char.IsLetterOrDigit(nombre[Prefijo.Length]));
    }

    internal static CredencialOffice[] Listar()
    {
        int cantidad;
        IntPtr lista;
        if (!CredEnumerateW(Prefijo + "*", 0, out cantidad, out lista))
        {
            int error = Marshal.GetLastWin32Error();
            if (error == 1168) return new CredencialOffice[0];
            throw new Win32Exception(error);
        }
        try
        {
            var resultado = new List<CredencialOffice>();
            for (int i = 0; i < cantidad; i++)
            {
                var e = (Entrada)Marshal.PtrToStructure(Marshal.ReadIntPtr(lista, i * IntPtr.Size), typeof(Entrada));
                string nombre = Marshal.PtrToStringUni(e.Destino);
                if (Admitida(nombre, e.Tipo))
                    resultado.Add(new CredencialOffice(nombre, Marshal.PtrToStringUni(e.Usuario),
                        ((long)e.Fecha.dwHighDateTime << 32) | (uint)e.Fecha.dwLowDateTime));
            }
            resultado.Sort((a, b) => StringComparer.OrdinalIgnoreCase.Compare(a.ToString(), b.ToString()));
            return resultado.ToArray();
        }
        finally { CredFree(lista); }
    }

    internal static bool Vigente(CredencialOffice elegida, CredencialOffice[] actuales)
    {
        return elegida != null && Admitida(elegida.Destino, Generica) &&
            Array.Exists(actuales, c => c.Destino == elegida.Destino && c.Usuario == elegida.Usuario && c.fecha == elegida.fecha);
    }

    internal static void Quitar(CredencialOffice elegida)
    {
        if (!Vigente(elegida, Listar()))
            throw new InvalidOperationException("La credencial ha cambiado o ya no existe. Actualiza la lista y vuelve a elegir.");
        if (!CredDeleteW(elegida.Destino, Generica, 0))
            throw new Win32Exception(Marshal.GetLastWin32Error());
    }
}

internal sealed class AsistenteOffice : Form
{
    readonly ComboBox entradas = Selector("Credencial de Office");
    readonly ComboBox cuenta = Selector("Uso de la cuenta afectada");
    readonly TextBox nombre = new TextBox { ReadOnly = true, Multiline = true, ScrollBars = ScrollBars.Vertical, Height = 66, Dock = DockStyle.Top };
    readonly Button quitar = new Button { Text = "Quitar credencial…", AutoSize = true, Enabled = false };
    readonly Button abrir = new Button { Text = "Abrir cuentas de Windows", AutoSize = true, Enabled = false };
    readonly Label aviso = new Label { AutoSize = true, Dock = DockStyle.Top, UseMnemonic = false };
    readonly Func<CredencialOffice[]> listar;
    readonly Action<CredencialOffice> eliminar;
    readonly Action comprobar;

    static ComboBox Selector(string titulo)
    {
        return new ComboBox { AccessibleName = titulo, Dock = DockStyle.Top, DropDownStyle = ComboBoxStyle.DropDownList };
    }

    internal AsistenteOffice(Func<CredencialOffice[]> listar, Action<CredencialOffice> eliminar, Action comprobar)
    {
        this.listar = listar;
        this.eliminar = eliminar;
        this.comprobar = comprobar;
        Text = "Reparador Outlook365 · CAA50021";
        StartPosition = FormStartPosition.CenterParent;
        Font = new Font("Segoe UI", 10);
        BackColor = Color.FromArgb(246, 248, 251);
        ForeColor = Color.FromArgb(28, 44, 63);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(650, 540);
        MinimumSize = new Size(500, 430);
        var panel = new TableLayoutPanel { Dock = DockStyle.Fill, AutoScroll = true, ColumnCount = 1, Padding = new Padding(20) };
        panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        Controls.Add(panel);
        var actualizar = new Button { Text = "Actualizar lista", AutoSize = true };
        var cerrar = new Button { Text = "Cerrar", AutoSize = true, DialogResult = DialogResult.Cancel };
        CancelButton = cerrar;
        panel.Controls.Add(new Label { Text = "Error CAA50021", Font = new Font(Font.FontFamily, 17, FontStyle.Bold), AutoSize = true });
        panel.Controls.Add(Paso("1. Cierra Office y Teams. Comprueba que estás en la sesión de Windows afectada."));
        panel.Controls.Add(Paso("2. Elige la credencial MicrosoftOffice16 que corresponde a la cuenta con el error."));
        panel.Controls.Add(entradas);
        panel.Controls.Add(nombre);
        panel.Controls.Add(Fila(actualizar, quitar));
        panel.Controls.Add(Paso("3. ¿Usas esa misma cuenta para iniciar sesión en Windows?"));
        cuenta.Items.AddRange(new object[] { "No, es una cuenta adicional de Office", "Sí, es mi cuenta de Windows", "No estoy seguro" });
        panel.Controls.Add(cuenta);
        panel.Controls.Add(aviso);
        panel.Controls.Add(Fila(abrir));
        panel.Controls.Add(Paso("4. Si has hecho cambios, guarda tu trabajo, reinicia Windows y vuelve a iniciar sesión en Office."));
        panel.Controls.Add(Fila(cerrar));

        entradas.SelectedIndexChanged += delegate
        {
            var seleccion = entradas.SelectedItem as CredencialOffice;
            quitar.Enabled = seleccion != null;
            nombre.Text = seleccion == null ? "" : "Usuario: " +
                (seleccion.Usuario.Length == 0 ? "Windows no indica el usuario" : seleccion.Usuario) +
                "\r\nDestino: " + seleccion.Destino;
            cuenta.SelectedIndex = -1;
        };
        cuenta.SelectedIndexChanged += delegate { RevisarCuenta(); };
        actualizar.Click += delegate { Cargar(""); };
        quitar.Click += delegate { Retirar(); };
        abrir.Click += delegate
        {
            if (cuenta.SelectedIndex != 0) return;
            try { Process.Start(new ProcessStartInfo("ms-settings:workplace") { UseShellExecute = true }); }
            catch (Exception ex) { aviso.Text = ex.Message; }
        };
        Shown += delegate { Cargar(""); };
        RevisarCuenta();
    }

    static Label Paso(string texto)
    {
        return new Label { Text = texto, AutoSize = true, Dock = DockStyle.Top, Margin = new Padding(3, 10, 3, 5) };
    }

    static FlowLayoutPanel Fila(params Control[] controles)
    {
        var fila = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Margin = Padding.Empty };
        fila.Controls.AddRange(controles);
        return fila;
    }

    void RevisarCuenta()
    {
        abrir.Enabled = cuenta.SelectedIndex == 0;
        switch (cuenta.SelectedIndex)
        {
            case 0:
                aviso.Text = "En Windows, revisa solo la cuenta adicional afectada. Si la conexión gestiona el equipo, consulta con TI antes de desconectarla.";
                break;
            case 1:
                aviso.Text = "Conserva la conexión de tu cuenta de Windows. Omite la desconexión.";
                break;
            default:
                aviso.Text = "Si tienes dudas, no desconectes ninguna cuenta. Consulta con TI.";
                break;
        }
    }

    void Cargar(string resultado)
    {
        entradas.Items.Clear();
        quitar.Enabled = false;
        entradas.Enabled = false;
        cuenta.SelectedIndex = -1;
        try
        {
            var lista = listar();
            entradas.Items.AddRange(lista);
            entradas.SelectedIndex = -1;
            entradas.Enabled = lista.Length > 0;
            entradas.DropDownWidth = entradas.Width;
            foreach (var item in lista)
                entradas.DropDownWidth = Math.Max(entradas.DropDownWidth, Math.Min(Screen.FromControl(this).WorkingArea.Width - 48,
                    TextRenderer.MeasureText(item.ToString(), Font).Width + 32));
            nombre.Text = resultado + (lista.Length == 0
                ? "No se encontraron credenciales genéricas de MicrosoftOffice16. Puedes pasar al paso 3."
                : "Credenciales disponibles: " + lista.Length + ". Elige solo la que reconozcas. Si tienes dudas, omite este paso.");
        }
        catch (Exception ex) { nombre.Text = resultado + "No se pudo consultar el Administrador de credenciales. " + ex.Message; }
    }

    void Retirar()
    {
        var elegida = entradas.SelectedItem as CredencialOffice;
        if (elegida == null) return;
        try
        {
            comprobar();
            if (MessageBox.Show(this, "¿Quitar solo esta credencial de Windows?\r\n\r\n" + elegida +
                "\r\n\r\nLos respaldos de caché no recuperan esta credencial. Office puede pedirte que vuelvas a iniciar sesión.",
                Text, MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
            comprobar();
            eliminar(elegida);
            Cargar("Credencial eliminada. ");
        }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
    }
}
