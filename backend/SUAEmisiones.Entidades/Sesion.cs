using System;
using System.Collections.Generic;
using System.Data.Common;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SUAEmisiones.Entidades
{
    public static class Sesion
    {
        ///// <summary>
        ///// La aplicacion 
        ///// </summary>
        //public static bool IsBusy { get; set; }

        /// <summary>
        /// RFC de la empresa
        /// </summary>
        public static string RFC { get; set; }


        /// <summary>
        /// Ejercicio
        /// </summary>
        public static int? Ejercicio { get; set; }


        /// <summary>
        /// Nombre de la empresa
        /// </summary>
        public static string Nombre { get; set; }
        public static string Encargado { get; set; }
        public static string Gerente { get; set; }
        public static string Socio { get; set; }

        ///// <summary>
        ///// Obtiene la conexion para el entitty framework para la base de DIMSS
        ///// </summary>
        ///// <param name="_timeOut"></param>
        ///// <returns></returns>
        //public static DbConnection getConexionEFDIMSS(int _timeOut = 0)
        //{
        //    return getConexionEF("DIMSS", _timeOut);
        //}

        //public static string getConexionEFDTOOL(int _timeOut = 0)
        //{
        //    return getConexionBD("DTOOL", false, _timeOut);
        //}

        //public static string getConexionEFEmpresas(int _timeOut = 0)
        //{
        //    return getConexionBD("Empresas", false, _timeOut);
        //}

        //public static string getConexionEFRFCDTool(string Rfc, int _timeOut = 0)
        //{
        //    string cadena = getConexionBD("DTOOL", false, _timeOut).Replace("Contribuyentes", Rfc.Replace("&", "").Replace("Ñ", "N"));
        //    return cadena;
        //}

        /// <summary>
        /// Obtiene el nombre con la conexion tipo Entity Framework
        /// </summary>
        /// <param name="_RFC">Nombre de la Conexion</param>
        /// <param name="_timeOut" delault="30">Time out</param>
        /// <returns></returns>
        //public static DbConnection getConexionEF(string _RFC, int _timeOut = 0)
        //{

        //    string provider = string.Empty;

        //    provider = "System.Data.SqlClient";


        //    var conn = DbProviderFactories.GetFactory(provider).CreateConnection();
        //    conn.ConnectionString = getConexionBD(_RFC, false, _timeOut);
        //    //try
        //    //{
        //    //	conn.Open();
        //    //}
        //    //catch
        //    //{
        //    //}
        //    return conn;

        //}

        //public static string getConexionEFMaster(int _timeout)
        //{
        //    return getConexionBD("master", false, _timeout);
        //}


        /// <summary>
        /// Obtiene la conexion a la instancia con la base de datos seleccionada
        /// </summary>
        /// <returns></returns>
        //public static string getConexionBD(string _database, bool _encrypt = false, int _timeOut = 0)
        //{
        //    string conexion = string.Empty;
        //    string database = string.Empty;

        //    if (string.IsNullOrEmpty(_database)) // Valida que el database exista
        //        database = "DIMSS";
        //    else
        //    {
        //        switch (_database)
        //        {
        //            case "DTOOL":
        //                database = "Contribuyentes";
        //                break;
        //            case "master":
        //            case "DIMSS":
        //            case "Contribuyentes":
        //            case "Empresas":
        //                database = _database;
        //                break;
        //            default:
        //                database = "DIMSS_" + _database;
        //                database = database.Replace("&", "").Replace("Ñ", "N");
        //                break;
        //        }
        //    }

        //    if (Sql.Server.ToUpper().Contains(@"\SQLXMLTOOL"))
        //    {
        //        conexion = "Data Source=" + Sql.Server + ";" + "Initial Catalog=" + database + ";Integrated Security=True;Connection Timeout=0;MultipleActiveResultSets = True;App = DIMSS16;";
        //    }
        //    else
        //    {
        //        //string password = (!_encrypt) ? Sql.password : Sql.EncryptedPassword;
        //        string password = Sql.password;

        //        if (database.ToUpper() == "MASTER")
        //            _timeOut = 0;

        //        conexion = "Data Source=" + Sql.Server + ";" + "Initial Catalog=" + database + ";User id=" + Sql.UserID + ";" + "Password=" + password + ";Connection Timeout= " + _timeOut + " ;Integrated Security=false;MultipleActiveResultSets = True; App = XmlTool16;";
        //    }


        //    return conexion;
        //}

        /// <summary>
        /// Cadena de conexion
        /// </summary>
        public static string ConnectionString { get; set; }

        /// <summary>
        /// Cadena de conexion de la empresa
        /// </summary>
        public static string CSEmpresa { get; set; }

        ///// <summary>
        ///// usuario del sistema(Por implementar)
        ///// </summary>
        //public static Usuario User { get; set; }

        /// <summary>
        /// Error a mostrar
        /// </summary>
        public static string Error { get; set; }

        /// <summary>
        /// Ruta de Instalación
        /// </summary>
        //public static string RutaInstalacion = Application.ExecutablePath.Replace("\\DIMSS.exe", "");//{ get; set; }
        public static int id_user;
        public static bool user_bloqueado;


        /// <summary>
        /// Ruta de descargas(Por implementar)
        /// </summary>
        public static string RutaDescargas { get; set; }


        /// <summary>
        /// Version de SQL
        /// </summary>
        public static int VersionSQL { get; set; }

        /// <summary>
        /// Numero de filas a brincar de la paginacion
        /// </summary>
        public static int SkypRows { get; set; }

        /// <summary>
        /// Numero de filas de paginacion
        /// </summary>
        public static int TakeRows { get; set; }

        /// <summary>
        /// Configuracion de la Nómina
        /// </summary>
        //public static ConfNomina Nomina { get; set; }


        /// <summary>
        /// Carpeta de Trabajo actual
        /// </summary>
        public static string CarpetaTrabajo { get; set; }

        /// <summary>
        /// Meses de Nomina
        /// </summary>
        public static List<string> MesesNom { get; set; }


        /// <summary>
        /// Factor de la cuota fija
        /// </summary>
        public static decimal? FactorCuotaFija { get; set; }

        /// <summary>
        /// Dias de Puntualidad
        /// </summary>
        public static int DiasPuntualidad { get; set; }

        /// <summary>
        /// Dias de Asistencia
        /// </summary>
        public static int DiasAsistencia { get; set; }



        /// <summary>
        /// Seguridad de SQL
        /// </summary>
        //public static Seguridad seguridad { get; set; }

        /// <summary>
        /// COnfiguracion de SQL
        /// </summary>
        //public static SqlConf Sql { get; set; }

        /// <summary>
        /// Metodo para limpiar la Sesion
        /// </summary>
        public static void Clear()
        {
            RFC = string.Empty;
            Nombre = string.Empty;
            Ejercicio = null;
            Error = "";
        }


        /// <summary>
        /// Configuracion de Factor de Integracion
        /// </summary>
        //public static CFI FactorIntegracion { get; set; }


        /// <summary>
        /// Total de Empleados
        /// </summary>
        public static int Emp { get; set; }

        /// <summary>
        /// Años
        /// </summary>
        public static int Anios { get; set; }

        /// <summary>
        /// Total de CFDI
        /// </summary>
        public static int Cfdis { get; set; }


        ///// <summary>
        ///// usuario
        ///// </summary>
        //public static Usuario Usuario { get; set; }


        /// <summary>
        /// Determina si hubo alguna falla al cargar la aplicacion o fue cancelado el inicio de sesion de RED en caso positivo cierra la aplicacion.
        /// </summary>
        public static bool Salir { get; set; }
        /// <summary>
        /// Perfil del usuario actual
        /// </summary>
        //public static Perfil Perfil { get; set; }

        public static string VersionUI { get; set; }

        public static int MaxHilos { get; set; }
    }
}
