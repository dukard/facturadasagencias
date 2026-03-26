using System;
using System.Collections.Generic;
using System.Text;
using System.Threading.Tasks;
using System.Data;
using System.Data.SqlClient;
using Oracle.ManagedDataAccess.Client;
using System.Data.Odbc;
using System.Data.OleDb;

namespace facturadasagencias
{
    class agenda
    {
        System.Timers.Timer mytimer = null;
        double intervalo = (60000*30);
        DateTime hoy;
        int hora, minuto, lashoras;
        TimeSpan start, end, now;        
        string error = "", cns = "", min, elodbc;
        DataTable aux, dt,dt2;
        private SqlConnection cnx;
        OdbcConnection conn;
        private OracleConnection cnx2;


        public void Start()
        {
            mytimer = new System.Timers.Timer(intervalo);
            mytimer.AutoReset = true;
            mytimer.Enabled = true;
            mytimer.Start();
            mytimer.Elapsed += new System.Timers.ElapsedEventHandler(mytimer_elapsed);
        }

        private void mytimer_elapsed(object sender, System.Timers.ElapsedEventArgs e)
        {
            archivo();
        }


        void archivo()
        {
            try
            {
                if (DateTime.Today.DayOfWeek == DayOfWeek.Sunday) return;

                if (DateTime.Today.DayOfWeek == DayOfWeek.Saturday)
                {
                    lashoras = int.Parse(DateTime.Now.ToString("HH"));
                    if ((lashoras < 9) || (lashoras > 13))
                    {
                        return;
                    }
                }
                
                start = new TimeSpan(9, 0, 0);
                end = new TimeSpan(19, 0, 0);
                now = DateTime.Now.TimeOfDay;

                if (((now > start) && (now < end)))
                {
                    int i;                    
                    string sql1;
                    string C_MARCA, C_AGENCIA, C_VFACTURADAS, C_PFACTURADAS;                    

                    //obtener agencias
                    sql1 = "select * from lista_agencias with (nolock) order by marca,agencia";

                    if (get_dato(sql1))
                    {
                        aux = dt.Copy();
                        dt.Dispose();

                        //sql1 = "IF OBJECT_ID('facturadasagencias', 'U') IS NOT NULL DROP TABLE facturadasagencias";
                        //mod_sql(sql1);
                        //sql1 = "create table facturadasagencias (MARCA varchar(30),AGENCIA varchar(50),VFACTURADAS varchar(10),PFACTURADAS varchar(10))";
                        //mod_sql(sql1);

                        for (i = 0; i < aux.Rows.Count; i++)
                        {
                            C_MARCA = aux.Rows[i][1].ToString();
                            C_AGENCIA = aux.Rows[i][2].ToString();
                            C_VFACTURADAS = "0";
                            C_PFACTURADAS = "0";                            

                            if (conexion11("venta", C_MARCA, C_AGENCIA))
                            {
                                if (dt.Rows.Count > 0) C_VFACTURADAS = dt.Rows[0][2].ToString();
                                dt.Dispose();
                                dt = null;
                            }

                            if (conexion11("postventa", C_MARCA, C_AGENCIA))
                            {
                                if (dt.Rows.Count > 0) C_PFACTURADAS = dt.Rows[0][2].ToString();
                                dt.Dispose();
                                dt = null;
                            }


                            sql1 = "select * from facturadasagencias where MARCA='" + C_MARCA + "' and AGENCIA='" + C_AGENCIA + "'";

                            if (get_dato(sql1))
                            {
                                //sql1 = "update facturadasagencias set VFACTURADAS='" + C_VFACTURADAS + "',PFACTURADAS='" + C_PFACTURADAS + "' where MARCA='" + C_MARCA + "' and AGENCIA='" + C_AGENCIA + "'";
                                
                                if (C_VFACTURADAS != "0") sql1 = "update facturadasagencias set VFACTURADAS='" + C_VFACTURADAS + "' where MARCA='" + C_MARCA + "' and AGENCIA='" + C_AGENCIA + "'";
                                
                                if (C_PFACTURADAS != "0") sql1 = "update facturadasagencias set PFACTURADAS='" + C_PFACTURADAS + "' where MARCA='" + C_MARCA + "' and AGENCIA='" + C_AGENCIA + "'";                                
                            }
                            else
                            {
                                sql1 = "insert into facturadasagencias values('" + C_MARCA + "','" + C_AGENCIA + "','" + C_VFACTURADAS + "','" + C_PFACTURADAS + "')";
                            }

                            mod_sql(sql1);

                        }  //end for  ciclo de agencias
                    }   //end lista_agencias

                }                    
            }
            catch (Exception er)
            {
                string ruta = @"C:\log_de_errores_facturadas.txt";
                System.IO.StreamWriter writearchivo = new System.IO.StreamWriter(ruta, true);
                writearchivo.WriteLine(er.ToString());
                writearchivo.Close();
            }
        }

        private bool get_dato(String cad)
        {
            return show_sql(cad);
        }

        public bool show_sql(String sql)
        {            
            try
            {
                if (conexion("cons", sql))
                {
                    if (dt.Rows.Count < 1)
                    {
                        error = "Sin Datos";
                        dt.Dispose();
                        dt = null;
                        return false;
                    }
                    else
                    {                        
                        return true;
                    }
                }
                else
                {
                    return false;
                }
            }
            catch (Exception er)
            {
                error = er.ToString();
                string ruta = @"C:\log_de_errores_facturadas2.txt";
                System.IO.StreamWriter writearchivo = new System.IO.StreamWriter(ruta, true);
                writearchivo.WriteLine(er.ToString());
                writearchivo.Close();
                return false;
            }
        }

        public bool mod_sql(String sql)
        {
            return conexion("mod", sql);            
        }

        public bool conexion(String tipo, String sql)
        {
            if (tipo == "cons")
            {
                if (!conectar()) return false;
                try
                {
                    SqlCommand sqlCmd = new SqlCommand(sql, cnx);
                    SqlDataAdapter sqlDa = new SqlDataAdapter(sqlCmd);
                    dt = new DataTable();
                    sqlDa.Fill(dt);
                    cnx.Close();
                    cnx.Dispose();
                    cnx = null;
                    sqlCmd.Dispose();
                    sqlCmd = null;
                    sqlDa.Dispose();
                    sqlDa = null;
                    return true;
                }
                catch (Exception ex)
                {
                    error = ex.ToString();
                    cnx.Close();
                    cnx.Dispose();
                    return false;
                }

            }
            if (tipo == "mod")
            {
                if (!conectar()) return false;
                try
                {
                    SqlCommand cmd;
                    cmd = new SqlCommand(sql, cnx);
                    cmd.ExecuteNonQuery();
                    cnx.Close();
                    cnx = null;
                    cmd.Dispose();
                    cmd = null;
                    return true;
                }
                catch (Exception ex)
                {
                    error = ex.ToString();
                    cnx.Close();
                    string ruta = @"C:\log_de_errores_facturadas3.txt";
                    System.IO.StreamWriter writearchivo = new System.IO.StreamWriter(ruta, true);
                    writearchivo.WriteLine(ex.ToString());
                    writearchivo.Close();
                    return false;
                }
            }
            return false;
        }

        private bool conectar()
        {
            try
            {
                cns = "Data Source=192.168.11.171,1433;Initial Catalog = dukard_db; User ID = dukard_user; Password = ansinas8;";
                cnx = new SqlConnection(cns);
                cnx.Open();
                return (cnx.State == ConnectionState.Open);
            }
            catch (Exception ex)
            {
                error = ex.ToString();
                if (cnx.State == ConnectionState.Open) cnx.Close();
                cnx.Dispose();
                string ruta = @"C:\log_de_errores_facturadas4.txt";
                System.IO.StreamWriter writearchivo = new System.IO.StreamWriter(ruta, true);
                writearchivo.WriteLine(ex.ToString());
                writearchivo.Close();
                return false;
            }

        }


        public bool conexion11(String quien, String marca, String agencia)
        {
            int ip = 0;
            string filtro = "";
            try
            {
                if (marca == "MERCEDES BENZ") return false;

                if (marca == "NISSAN")
                {
                    if (agencia == "SAN JERONIMO")
                    {
                        ip = 133;
                    }
                    else
                    {
                        return false;
                    }
                }
                else if (marca == "KIA")
                {
                    if (agencia == "GONZALITOS")
                    {
                        ip = 88;
                        filtro = " and EMPR_EMPRESAID='3' and AGEN_IDAGENCIA='2'";
                    }
                    else if (agencia == "LINDA VISTA")
                    {
                        ip = 41;
                        filtro = " and EMPR_EMPRESAID='3' and AGEN_IDAGENCIA='1'";
                    }
                    else if (agencia == "REYNOSA") ip = 173;
                    else if (agencia == "LAREDO") ip = 78;
                    else if (agencia == "SANTA CATARINA")
                    {
                        ip = 88;
                        filtro = " and EMPR_EMPRESAID='4' and AGEN_IDAGENCIA='5'";
                    }
                }
                else if (marca == "MG")
                {
                    if (agencia == "LINDA VISTA")
                    {
                        ip = 251;
                        filtro = " and EMPR_EMPRESAID='4' and AGEN_IDAGENCIA='10'";
                    }
                    else if (agencia == "LAS TORRES")
                    {
                        ip = 251;
                        filtro = " and EMPR_EMPRESAID='3' and AGEN_IDAGENCIA='9'";
                    }
                    else if (agencia == "VALLE")
                    {
                        ip = 251;
                        //filtro = " and EMPR_EMPRESAID='5' and AGEN_IDAGENCIA='11' and AGEN_NOMAGENCIA='MG VALLE'";
                        filtro = " and EMPR_EMPRESAID='5' and AGEN_IDAGENCIA='11'";
                    }
                    else if (agencia == "JURIQUILLA")
                    {
                        ip = 251;
                        filtro = " and EMPR_EMPRESAID='7' and AGEN_IDAGENCIA='13'";
                    }
                    else if (agencia == "LOMAS VERDES")
                    {
                        ip = 251;
                        //filtro = " and EMPR_EMPRESAID='8' and AGEN_IDAGENCIA='14' and AGEN_NOMAGENCIA='MG LOMAS VER'";
                        filtro = " and EMPR_EMPRESAID='8' and AGEN_IDAGENCIA='14'";
                    }
                    else if (agencia == "TIJUANA")
                    {
                        ip = 251;
                        filtro = " and EMPR_EMPRESAID='11' and AGEN_IDAGENCIA='17'";
                    }
                    else if (agencia == "CORREGIDORA")
                    {
                        ip = 251;
                        filtro = " and EMPR_EMPRESAID='6' and AGEN_IDAGENCIA='12'";
                    }
                    else if (agencia == "LOPEZ MATEOS")
                    {
                        ip = 251;
                        filtro = " and EMPR_EMPRESAID='10' and AGEN_IDAGENCIA='16'";
                    }
                    else if (agencia == "LAREDO")
                    {
                        ip = 251;
                        filtro = " and EMPR_EMPRESAID='9' and AGEN_IDAGENCIA='15'";
                    }
                }
                else if (marca == "CHRYSLER")
                {
                    if (agencia == "CUMBRES") ip = 75;
                    else if (agencia == "SANTA LUCIA") ip = 79;
                    else if (agencia == "P.ABASTOS") ip = 79;
                    else if (agencia == "LINARES") ip = 79;
                    else if (agencia == "CONTRY") ip = 98;
                }
                else if (marca == "FORD")
                {
                    if (agencia == "VALLE") ip = 164;
                    else if (agencia == "VASCONCELOS") ip = 164;
                }
                else if ((marca == "FIAT") && (agencia == "CUMBRES")) ip = 75;
                else if (marca == "MITSUBISHI")
                {
                    if (agencia == "SANTA LUCIA")
                    {
                        ip = 79;
                        //filtro = " and EMPR_EMPRESAID = '14' and AGEN_IDAGENCIA = '4' and AGEN_NOMAGENCIA = 'CARONEMOTORS'";
                        filtro = " and EMPR_EMPRESAID = '14' and AGEN_IDAGENCIA = '4'";
                    }
                    else if (agencia == "SALTILLO")
                    {
                        ip = 79;
                        filtro = " and EMPR_EMPRESAID = '16' and AGEN_IDAGENCIA = '5'";
                        //filtro = " and EMPR_EMPRESAID = '16' and AGEN_IDAGENCIA = '5' and AGEN_NOMAGENCIA = ''";
                    }
                }
                else if ((marca == "ALFA ROMEO") && (agencia == "CONTRY")) ip = 98;
                else if ((marca == "CHEVROLET") && (agencia == "TLALPAN")) ip = 38;
                else if ((marca == "CHEVROLET") && (agencia == "LAS BOMBAS")) ip = 82;
                else if ((marca == "CHEVROLET") && (agencia == "RUIZ CORTINES")) ip = 159;
                else if ((marca == "CHEVROLET") && (agencia == "NOGALAR")) ip = 160;
                else if ((marca == "CHEVROLET") && (agencia == "CONCORDIA")) ip = 160;
                else if ((marca == "CHEVROLET") && (agencia == "LAS TORRES")) ip = 84;
                else if ((marca == "CHEVROLET") && (agencia == "ALLENDE")) ip = 84;
                else if ((marca == "CHEVROLET") && (agencia == "UNIVERSIDAD")) ip = 46;
                else
                {
                    if (show_minempresas(marca, agencia))
                    {
                        min = dt2.Rows[0][0].ToString();
                        elodbc = "dsn=" + dt2.Rows[0][1].ToString() + ";";
                        dt2.Dispose();
                        dt2 = null;
                    }
                    else
                    {
                        error = "Error: no conecto minempresas";
                        dt2.Dispose();
                        dt2 = null;
                        return false;
                    }
                    if (!conectar_oracle()) return false;
                    try
                    {
                        string sql1 = "";

                        //if (quien == "venta") sql1 = "SELECT PERIODO,EJERCICIO,DEBITOS FROM QUEST_ESTADISTICOS WHERE ORIGEN='VENTAS AUTOS NUEVOS' AND CLASE='MENUDEO' AND EJERCICIO=" + DateTime.Now.ToString("yyyy").ToString();
                        //else if (quien == "postventa") sql1 = "SELECT PERIODO,EJERCICIO,DEBITOS FROM QUEST_ESTADISTICOS WHERE ORIGEN='VENTAS TALLER' AND CLASE IN ('PUBLICO','GARANTIA') AND EJERCICIO=" + DateTime.Now.ToString("yyyy").ToString();

                        if (quien == "venta") sql1 = "SELECT PERIODO,EJERCICIO,sum(DEBITOS) DEBITOS  FROM QUEST_ESTADISTICOS WHERE ORIGEN='VENTAS AUTOS NUEVOS' AND CLASE='MENUDEO' AND EJERCICIO=" + DateTime.Now.ToString("yyyy").ToString() + " and PERIODO=" + int.Parse(DateTime.Now.ToString("MM").ToString()) + " group by PERIODO,EJERCICIO";
                        else if (quien == "postventa") sql1 = "SELECT PERIODO,EJERCICIO,sum(DEBITOS) DEBITOS FROM QUEST_ESTADISTICOS WHERE ORIGEN='VENTAS TALLER' AND CLASE IN ('PUBLICO','GARANTIA') AND EJERCICIO=" + DateTime.Now.ToString("yyyy").ToString() + " AND PERIODO=" + int.Parse(DateTime.Now.ToString("MM").ToString()) + " group by PERIODO,EJERCICIO";

                        OdbcCommand sqlCmd = new OdbcCommand(sql1, conn);
                        OdbcDataAdapter sqlDa = new OdbcDataAdapter(sqlCmd);
                        dt = new DataTable();
                        sqlDa.Fill(dt);
                        conn.Close();
                        conn.Dispose();
                        conn = null;
                        sqlCmd.Dispose();
                        sqlCmd = null;
                        sqlDa.Dispose();
                        sqlDa = null;
                        return true;
                    }
                    catch (Exception ex)
                    {
                        error = ex.ToString();
                        conn.Close();
                        conn.Dispose();
                        conn = null;
                        string ruta = @"C:\log_de_errores_facturadas8.txt";
                        System.IO.StreamWriter writearchivo = new System.IO.StreamWriter(ruta, true);
                        writearchivo.WriteLine(marca + " " + agencia + " " + ex.ToString());
                        writearchivo.Close();
                        return false;
                    }
                }

                if (ip > 0)
                {
                    if (conectar2(ip))
                    {
                        try
                        {
                            String sql1 = "";
                            ////String invent = data.Replace(" ", "% %");

                            if (marca == "KIA")
                            {
                                if (agencia == "GONZALITOS" || agencia == "SANTA CATARINA")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU'" + filtro + " and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU'" + filtro + " and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD'))  like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where TIPOVTA='SV'" + filtro + " and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD'))  like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV'" + filtro + " and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD'))  like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                                else if (agencia == "LINDA VISTA")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU'" + filtro + " and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD'))  like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where TIPOVTA='SV'" + filtro + " and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD'))  like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                                else if (agencia == "REYNOSA")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                                else if (agencia == "LAREDO")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                            }
                            if (marca == "MG")
                            {
                                /*if (agencia == "LINDA VISTA")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU'" + filtro + " and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where TIPOVTA='SV'" + filtro + " and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                                else if (agencia == "LINDA VISTA")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU'" + filtro + " and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where TIPOVTA='SV'" + filtro + "and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }*/

                                if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU'" + filtro + " and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where TIPOVTA='SV'" + filtro + " and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                            }
                            else if (marca == "CHRYSLER")
                            {
                                if (agencia == "CUMBRES")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='CNU' and MARC_DESCRIP!='FIAT' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='CNU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where EMPR_EMPRESAID='2' and AGEN_IDAGENCIA = '1' and TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                                else if (agencia == "SANTA LUCIA")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE IN ('CNU','CNU.') AND AGEN_NOMAGENCIA IN ('STALUCIA','LINARES') and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE IN ('CNU','CNU.') AND AGEN_NOMAGENCIA IN ('STALUCIA','LINARES') AND MARC_DESCRIP <>'FIAT' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where EMPR_EMPRESAID='3' and AGEN_IDAGENCIA != '4' and TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                                else if (agencia == "CONTRY")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE IN ('CNU','CNU.') AND FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE IN ('CNU','CNU.') AND MARC_DESCRIP <> 'FIAT' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where EMPR_EMPRESAID='3' and AGEN_IDAGENCIA != '4' and TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                                else if (agencia == "P.ABASTOS")
                                {
                                    if (quien == "venta") return false;
                                    else return false;
                                }
                                else if (agencia == "LINARES")
                                {
                                    if (quien == "venta") sql1 = "";
                                    else sql1 = "";
                                }
                            }
                            else if (marca == "FORD")
                            {
                                if (agencia == "VALLE")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and AGEN_NOMAGENCIA='VALLE' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and AGEN_NOMAGENCIA='VALLE' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where EMPR_EMPRESAID='3' and AGEN_IDAGENCIA = '1' and TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                                else if (agencia == "VASCONCELOS")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and AGEN_NOMAGENCIA='VASCONCELOS' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and AGEN_NOMAGENCIA='VASCONCELOS' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where EMPR_EMPRESAID='3' and AGEN_IDAGENCIA = '2' and TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                            }
                            else if (marca == "FIAT")
                            {
                                if (agencia == "CUMBRES")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='CNU' and MARC_DESCRIP='FIAT' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%'";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where EMPR_EMPRESAID='2' and AGEN_IDAGENCIA = '2' and TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%'";
                                }
                                else if (agencia == "SANTA LUCIA")
                                {
                                    if (quien == "venta") return false;
                                    else return false;
                                }
                            }
                            else if ((marca == "MITSUBISHI") && (agencia == "SANTA LUCIA"))
                            {
                                if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='MNU'" + filtro + " and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE IN ('MNU')" + filtro + " and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where TIPOVTA='SV'" + filtro + " and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                            }
                            else if ((marca == "MITSUBISHI") && (agencia == "SALTILLO"))
                            {
                                if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='MNU' and EMPR_EMPRESAID='16' and AGEN_IDAGENCIA='5' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE IN ('MNU') AND EMPR_EMPRESAID='16' and AGEN_IDAGENCIA='5' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where EMPR_EMPRESAID='16' and AGEN_IDAGENCIA='5' and TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                            }
                            else if (marca == "CHEVROLET")
                            {
                                if (agencia == "TLALPAN")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                                else if (agencia == "LAS BOMBAS")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else return false;
                                }
                                else if (agencia == "RUIZ CORTINES")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where EMPR_EMPRESAID='3' and AGEN_IDAGENCIA = '5' and TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                                else if (agencia == "NOGALAR")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and AGEN_NOMAGENCIA='NOGALAR' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and AGEN_NOMAGENCIA='NOGALAR' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where EMPR_EMPRESAID='3' and AGEN_IDAGENCIA = '7' and TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                                else if (agencia == "CONCORDIA")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and AGEN_NOMAGENCIA='CONCORDIA' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and AGEN_NOMAGENCIA='CONCORDIA' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else return false;
                                }
                                else if (agencia == "LAS TORRES")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and AGEN_NOMAGENCIA='LAS TORRES' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and AGEN_NOMAGENCIA='LAS TORRES' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where EMPR_EMPRESAID='3' and AGEN_IDAGENCIA = '3' and TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                                else if (agencia == "ALLENDE")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and AGEN_NOMAGENCIA='ALLENDE' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and AGEN_NOMAGENCIA='ALLENDE' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where EMPR_EMPRESAID='3' and AGEN_IDAGENCIA = '4' and TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                                else if (agencia == "UNIVERSIDAD")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                            }
                            else if (marca == "NISSAN")
                            {
                                if (agencia == "SAN JERONIMO")
                                {
                                    if (quien == "venta") sql1 = "select mes,anio,sum(ventas) ventas from (select to_number(SUBSTR(fecha,4,2)) as mes,to_number(SUBSTR(fecha,7,4)) as anio,sum(ventas) ventas from (select to_char(FAAU_FECHA, 'DD/MM/YYYY') fecha,(1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and to_number( to_char( FAAU_FECHA ,'YYYYMMDD' )) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%' union all select to_char(FAAU_FECHACANCELACION, 'DD/MM/YYYY') fecha,(-1) ventas from AUTOS.VT_VLIBRODEVENTAS where VEHI_CLAS_CLAVE='NU' and FAAU_FECHAENTREGA is not null and FORM_GRUPODEVENTADIR IN ('TRADICIONAL','FINANCIERA','FINANCIERA PLANTA','PLAN ONE') and To_number( to_char(FAAU_FECHACANCELACION ,'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by fecha order by anio,mes) group by anio,mes order by anio,mes";
                                    else sql1 = "select mes,anio,sum(ventas) ventas from (select count(agrupar) suma,agrupar,mes,anio,(1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA,4,2)) as mes,to_number(SUBSTR(FASE_FECHA,7,4)) as anio from AUTOS.SE_VVENTASSERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%')  group by agrupar,anio,mes union all select count(agrupar) suma,agrupar,mes,anio,(-1) ventas from (select (trim(FASE_FOLIO) || '-' || trim(FASE_ORSE_FOLIO)) agrupar,to_number(SUBSTR(FASE_FECHA1,4,2)) as mes,to_number(SUBSTR(FASE_FECHA1,7,4)) as anio from AUTOS.SE_VCANCELASERVICIOS_ARTURS where TIPOVTA='SV' and TIOR_DESCRIPCION != 'INTERNO' and to_number(to_char(TO_DATE(FASE_FECHA1),'YYYYMMDD')) like '" + DateTime.Now.ToString("yyyy").ToString() + DateTime.Now.ToString("MM").ToString() + "%') group by agrupar,anio,mes) group by anio,mes order by anio,mes";
                                }
                            }

                            OracleCommand cmd = new OracleCommand(sql1, cnx2);
                            OracleDataAdapter Da = new OracleDataAdapter(cmd);
                            dt = null;
                            dt = new DataTable();
                            Da.Fill(dt);
                            cnx2.Close();
                            cnx2.Dispose();                            
                            cnx2 = null;
                            cmd.Dispose();
                            cmd = null;
                            Da.Dispose();
                            Da = null;
                            return true;
                        }
                        catch (Exception ex)
                        {
                            error = "Error: Excepción1 " + ex.ToString();
                            cnx2.Close();
                            cnx2.Dispose();
                            cnx2 = null;
                            string ruta = @"C:\log_de_errores_facturadas9.txt";
                            System.IO.StreamWriter writearchivo = new System.IO.StreamWriter(ruta, true);
                            writearchivo.WriteLine(marca + " " + agencia + " :" + ex.ToString());
                            writearchivo.Close();
                            return false;
                        }
                    }
                    else
                    {
                        error = "Error: No Abrió";
                        string ruta = @"C:\log_de_errores_facturadas20.txt";
                        System.IO.StreamWriter writearchivo = new System.IO.StreamWriter(ruta, true);
                        writearchivo.WriteLine("Error: No Abrió");
                        writearchivo.Close();
                        return false;
                    }
                }

                return false;
            }
            catch (Exception ex)
            {
                error = ex.ToString();
                string ruta = @"C:\log_de_errores_facturadas6.txt";
                System.IO.StreamWriter writearchivo = new System.IO.StreamWriter(ruta, true);
                writearchivo.WriteLine(ex.ToString());
                writearchivo.Close();
                return false;
            }
        }








        private bool show_minempresas(String marca, String lugar)
        {   
            try
            {
                if (conexion("cons", "select minepresas,odbc from tagenandroid where marca='" + marca + "' and lugaragen='" + lugar + "'"))
                {
                    if (dt.Rows.Count < 1)
                    {
                        error = "Sin Datos";
                        dt.Dispose();
                        dt = null;
                        return false;
                    }
                    else
                    {
                        dt2 = dt.Copy();
                        dt.Dispose();
                        dt = null;
                        return true;
                    }
                }
                else
                {
                    dt.Dispose();
                    return false;
                }
            }
            catch (Exception er)
            {
                error = er.ToString();
                string ruta = @"C:\log_de_errores_facturadas5.txt";
                System.IO.StreamWriter writearchivo = new System.IO.StreamWriter(ruta, true);
                writearchivo.WriteLine(er.ToString());
                writearchivo.Close();
                return false;
            }
        }

        private bool conectar2(int ip)
        {
            try
            {
                cns = "Data Source=192.168.11." + ip + ":1521/SISTEMAS;User Id=CARONE;password=CARONE";
                cnx2 = new OracleConnection(cns);
                cnx2.Open();
                return (cnx2.State == ConnectionState.Open);
            }
            catch (Exception ex)
            {
                error = "Error: Excepción2 " + ex.ToString();
                if (cnx2.State == ConnectionState.Open) cnx2.Close();
                cnx2.Dispose();
                cnx2 = null;
                string ruta = @"C:\log_de_errores_facturadas7.txt";
                System.IO.StreamWriter writearchivo = new System.IO.StreamWriter(ruta, true);
                writearchivo.WriteLine(ex.ToString());
                writearchivo.Close();
                return false;
            }
        }


        private bool conectar_oracle()
        {
            try
            {
                conn = new OdbcConnection();
                conn.ConnectionString = elodbc;
                conn.Open();
                return (conn.State == ConnectionState.Open);
            }
            catch (Exception ex)
            {
                error = "Error: " + ex.ToString();
                if (conn.State == ConnectionState.Open) conn.Close();
                conn.Dispose();
                conn = null;
                return false;
            }
        }












    }
}
