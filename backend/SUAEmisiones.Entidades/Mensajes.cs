using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;

namespace SUAEmisiones.Entidades
{
    /// <summary>
	/// Tipo de mensaje que se mostrara
	/// </summary>
	public enum TipoMensaje
    {
        /// <summary>
        /// Error
        /// </summary>
        Error,
        /// <summary>
        /// Alerta
        /// </summary>
        Alerta,
        /// <summary>
        /// Aviso
        /// </summary>
        Aviso,
        /// <summary>
        /// Confirmación
        /// </summary>
        Confirmacion,
        /// <summary>
        /// Nota
        /// </summary>
        Nota,
        /// <summary>
        /// Información
        /// </summary>
        Informacion,
        /// <summary>
        /// Detenido
        /// </summary>
        Detenido
    }
    //public static class Mensajes
    //{
    //    /// <summary>
    //    /// Muestra un mensaje del tipo especificado con un titulo y contenido personalizados
    //    /// </summary>
    //    /// <param name="TipoMensaje">Tipo de mensaje
    //    /// (Error,Alerta,Aviso,Confirmacion,nota,Informacion,Detenido)</param>
    //    /// <param name="strTitulo">Titulo del Mensaje</param>
    //    /// <param name="strMensaje">Mensaje a Mostrar</param>
    //    public static void MostrarMensaje(TipoMensaje TipoMensaje, string strTitulo, string strMensaje, Window owner = null)
    //    {
    //        Window vowner = owner;
    //        if (vowner == null)
    //            vowner = Application.Current.MainWindow;
    //        RadWindow.Alert(new DialogParameters
    //        {
    //            Content = strMensaje,
    //            Closed = OnClosed,
    //            Owner = vowner,
    //            Header = strTitulo
    //        });

    //    }

    //    private static void OnClosed(object sender, WindowClosedEventArgs e)
    //    {
    //        var result = e.DialogResult;
    //        if (result == true)
    //        {
    //            // handle confirmation 
    //        }
    //    }

    //    /// <summary>
    //    /// Muestra un mensaje de confirmacion con el titulo
    //    /// </summary>
    //    /// <param name="strTitulo">Titulo del Mensaje</param>
    //    /// <param name="strMensaje">Pregunta a confirmar</param>
    //    /// <returns>MessageBoxResult</returns>
    //    public static bool MostrarMensajeConfirmacion(string strTitulo, string strMensaje, ContentControl owner)
    //    {
    //        DialogParameters parameters = new DialogParameters();
    //        parameters.Content = strMensaje;
    //        parameters.Header = strTitulo;
    //        parameters.Closed = CierraConfirma;
    //        parameters.Owner = owner;
    //        parameters.CancelButtonContent = "Cancelar";
    //        parameters.OkButtonContent = "Aceptar";

    //        RadWindow.Confirm(parameters);

    //        return rc.Value;
    //    }
    //    public static bool? rc { get; set; }
    //    private static void CierraConfirma(object sender, WindowClosedEventArgs e)
    //    {
    //        rc = e.DialogResult;

    //    }
    //    /// <summary>
    //    /// Crea una ventana de Ingreso de Texto(Tipo Input)
    //    /// </summary>
    //    /// <param name="Titulo">Titulo del Mensaje</param>
    //    /// <param name="Texto">Texto a solicitar</param>
    //    /// <returns></returns>
    //    public static string InputBox(string Titulo, string _Texto, ContentControl owner, ref bool resultado)
    //    {
    //        DialogParameters parameters = new DialogParameters();
    //        parameters.Content = _Texto;
    //        parameters.Header = Titulo;
    //        parameters.Closed = OnClosedI;
    //        parameters.Owner = owner;
    //        RadWindow.Prompt(parameters);
    //        //Microsoft.VisualBasic.Interaction.InputBox(Texto, Titulo, "");
    //        resultado = rc.Value;
    //        return Texto;
    //    }

    //    private static string Texto { get; set; }

    //    private static void OnClosedI(object sender, WindowClosedEventArgs e)
    //    {
    //        rc = e.DialogResult;
    //        if (e.PromptResult == null)
    //            Texto = "";
    //        else
    //            Texto = e.PromptResult;

    //    }
    //}
}
