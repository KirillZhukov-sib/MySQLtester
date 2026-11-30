using Autodesk.Revit.DB;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.ExtendedProperties;
using MySql.Data.MySqlClient;
using System;
using System.Collections.Generic;
using System.Data;
using System.Net.WebSockets;
using System.Runtime.Intrinsics.Arm;

class Program
{
    static void Main()
    {
        //1. получение по маске модели WaveNumber, BlockInternalGuid, индекса БЛ по волне
        //var conn1 = Solver.MakeConnectionString("DBED");
        //var conn2 = Solver.MakeConnectionString("DBEDEQU");
        //var conn3 = Solver.MakeConnectionString("testovk");
        //var result = Solver.Get_WN_Big(conn1, conn2, "0457-2.1");
        //int? wavenumber = result.wave;
        //string blockinternalguid = result.guid;
        //int? indexBL = result.indexBL;

        ////2. получение таблицы адресной программы элемент, код элемента, бренд
        //var APList = Solver.MakeApList(blockinternalguid, conn2);

        ////3. получить кэш бренд листа на волну/индекс
        //var BrendList = Solver.BL_Cache(conn2, indexBL);

        ////4. Корректировка изначального БЛ
        //var AdressBrendLinst = Solver.Completed_BL(BrendList, APList);        

        ////5. Занесение АБЛ а mysql
        //Solver.InsertData(conn3, AdressBrendLinst);

        //6.Подготовка основы для экспорта в xlsx
        //Solver.SpecFiller(Solver.MakeConnectionString("testovk"), Solver.MakeConnectionString("testovk"));

        //7.Coздание xlsx и перенос данных
        Solver.XslxMaker("0000-1.4");
    }
}

public class Solver
{
    public static string MakeConnectionString(string DB)
    {
        string connection = $"Server=94.228.125.175;Database={DB};Uid=zhukovk;Pwd=o?6JW83Xfu&pZ3;";
        return connection;
    }

    #region 1. Получение WaveNumber, BlockInternalGuid, индекса бренд листа
    public static (string guid, int? wave, int? indexBL) Get_WN_Big(string DB1, string DB2, string modelName)
    {
        int? wavenumber = null;
        string blockinternalguid = null;
        int? index = null;

        string connstring1 = MakeConnectionString(DB1);
        using (MySqlConnection conn1 = new MySqlConnection(connstring1))
        {
            conn1.Open();
            string query = @"SELECT BlockInternalGuid, WaveNumber
                            FROM DBED.MainTable_Blocks
                            WHERE BlockShortCode = @modelName
                            LIMIT 1";
            using (var cmd = new MySqlCommand(query, conn1))
            {
                cmd.Parameters.AddWithValue("@modelName", modelName);
                using (var reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        blockinternalguid = reader.IsDBNull(0) ? "" : Convert.ToString(reader.GetValue(0));
                        wavenumber = reader.IsDBNull(1) ? (int?)null : Convert.ToInt32(reader.GetValue(1));
                    }
                }
            }
        }
        string connstring2 = MakeConnectionString(DB2);
        using (MySqlConnection conn2 = new MySqlConnection(connstring2))
        {
            conn2.Open();
            string query = @"SELECT guid_ov1
                            FROM DBEDEQU.Waves_BLTable_Belonging
                            WHERE wave_number = @wavenumber
                            LIMIT 1";
            using (var cmd = new MySqlCommand(query, conn2))
            {
                cmd.Parameters.AddWithValue("@wavenumber", wavenumber);
                index = Convert.ToInt32(cmd.ExecuteScalar());
            }
        }
        return (blockinternalguid, wavenumber, index);
    }
    #endregion

    #region 2. Выгрузка адресной программы с получением id типа элемента
    public static List<(string element, string brend, int? pos_id)> MakeApList(string guid, string DB) //перебить на словарь 
    {
        string connstring1 = MakeConnectionString(DB);
        //var result = new Dictionary<string, string>();

        var result = new List<(string element, string brend, int? pos_id)>();
        var pos_index = new Dictionary<string, int?>();

        using (MySqlConnection conn = new MySqlConnection(connstring1))
        {
            conn.Open();
            string query0 = @"SELECT position_id, 
                                    position_ftype_code,
                                    position_construction_code, 
                                    position_connector1_code, 
                                    position_connector2_code
                            FROM DBEDEQU.Equip_positions_pipes";
            using (MySqlCommand cmd = new MySqlCommand(query0, conn))
            {
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        string part1 = reader.IsDBNull(1) ? "" : reader.GetString(1);
                        string part2 = reader.IsDBNull(2) ? "" : reader.GetString(2);
                        string part3 = reader.IsDBNull(3) ? "" : reader.GetString(3);
                        string part4 = reader.IsDBNull(4) ? "" : reader.GetString(4);
                        string key = part1 + "_" + part2 + "_" + part3 + "-" + part4;
                        int? pos_id = reader.IsDBNull(0) ? 0 : reader.GetInt32(0);
                        pos_index[key] = pos_id;
                    }
                }
            }
            //реализовать определние нужной таблицы AP_Table_wave_13 
            string query1 = @"SELECT * 
                            FROM DBEDEQU.AP_Table_wave_13 
                            WHERE BlockInternalGuid = @guid
                            LIMIT 1";
            using (MySqlCommand cmd = new MySqlCommand(query1, conn))
            {
                cmd.Parameters.AddWithValue("@guid", guid);
                using (var reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        for (int i = 1; i < reader.FieldCount; i++)//сделать поуниверсальнее, чтобы код сам понимал где нужные колонки
                        {
                            string element = reader.GetName(i);
                            element = element.Remove(0, 2);
                            string brend = reader.IsDBNull(i) ? "нет производителя" : reader.GetString(i);
                            int? indexpos = pos_index[element];
                            result.Add((element, brend, indexpos));
                        }
                    }
                }
            }
        }
        return result;
    }
    #endregion

    #region 3. Получение изначального БЛ
    public static List<AdressBrendListElements> BL_Cache(string DB, int? index_BL)
    {
        var result = new List<AdressBrendListElements>();

        string connstring = MakeConnectionString(DB);
        using (MySqlConnection conn = new MySqlConnection(connstring))
        {
            conn.Open();
            string query = @"SELECT id, GUID, pipes_manufacturer, pipes_article,
                                    pipes_position_id, pipes_size, pipes_modification,
                                    pipes_workpressure
                            FROM DBEDEQU.Equip_BLTable_Pipes
                            WHERE GUID = @index";
            using (MySqlCommand cmd = new MySqlCommand(query, conn))
            {
                cmd.Parameters.AddWithValue("@index", index_BL);
                using (var reader = cmd.ExecuteReader())
                {
                    //while (reader.Read())
                    {
                        result.Add(new AdressBrendListElements
                        {
                            id = reader.IsDBNull(0) ? null : Convert.ToInt32(reader.GetValue(0)),
                            GUID = reader.IsDBNull(1) ? null : Convert.ToInt32(reader.GetValue(1)),
                            pipes_manufacturer = reader.IsDBNull(2) ? "" : reader.GetString(2),
                            pipes_article = reader.IsDBNull(3) ? "" : reader.GetString(3),
                            pipes_position_id = reader.IsDBNull(4) ? null : Convert.ToInt32(reader.GetValue(4)),
                            pipes_size = reader.IsDBNull(5) ? "" : reader.GetString(5),
                            pipes_modification = reader.IsDBNull(6) ? "" : reader.GetString(6),
                            pipes_workpressure = reader.IsDBNull(7) ? "" : reader.GetString(7),
                        });
                    }
                }
            }
        }
        //var x = result.GroupBy(x=>(x.pipes_position_id, x.pipes_size));
        //return x;
        return result;
    }
    #endregion

    #region 4. Корректировка изначального БЛ под АП
    public static List<AdressBrendListElements> Completed_BL(List<AdressBrendListElements> BLcache, List<(string element, string brend, int? pos_id)> AP)
    {
        //var result = new List<AdressBrendListElements>();
        var cache = BLcache
            .GroupBy(x => x.pipes_position_id)
            .ToDictionary(g => g.Key, g => g.GroupBy(x => x.pipes_size).ToDictionary(sg => sg.Key, sg => sg.ToList()));

        foreach (var b in AP) // заголовок элемента
        {
            var pos = b.pos_id;
            var br = b.brend;

            if (!cache.TryGetValue(pos, out var bySize))
                continue;

            //var workcache = cache[pos]; // кэш для элемента по id_position

            foreach (var kvp in bySize) // шерстим по size, "kvp" - группа по размеру 
            {
                kvp.Value.RemoveAll(a => string.Equals(a.pipes_manufacturer, br));//противоречие
            }
        }
        return cache
            .SelectMany(posKvp => posKvp.Value)
            .SelectMany(sizeKvp => sizeKvp.Value)
            .ToList();
    }
    #endregion

    #region 5. Занесение адресного бренд листа в таблицу MYSQL
    public static void InsertData(string DB, List<AdressBrendListElements> abl)

    {
        string connstring = MakeConnectionString(DB);

        using (MySqlConnection conn = new MySqlConnection(connstring))
        {
            conn.Open();
            string query = @"INSERT INTO testovk.Test_ABL
                            (GUID, 
                            pipes_manufacturer,
                            pipes_article,
                            pipes_position_id,
                            pipes_size,
                            pipes_modification,
                            pipes_workpressure)
                            VALUES
                            (@guid,
                            @pipes_manufacturer,
                            @pipes_article,
                            @pipes_position_id,
                            @pipes_size,
                            @pipes_modification,
                            @pipes_workpressure)";

            foreach (var a in abl)
            {
                using (MySqlCommand cmd = new MySqlCommand(query, conn))
                {
                    cmd.Parameters.AddWithValue("@guid", a.GUID ?? 0);
                    cmd.Parameters.AddWithValue("@pipes_manufacturer", a.pipes_manufacturer ?? "");
                    cmd.Parameters.AddWithValue("@pipes_article", a.pipes_article ?? "");
                    cmd.Parameters.AddWithValue("@pipes_position_id", a.pipes_position_id ?? 0);
                    cmd.Parameters.AddWithValue("@pipes_size", a.pipes_size ?? "");
                    cmd.Parameters.AddWithValue("@pipes_modification", a.pipes_modification ?? "");
                    cmd.Parameters.AddWithValue("@pipes_workpressure", a.pipes_workpressure ?? "");
                    cmd.ExecuteNonQuery();
                }
            }
        }

    }
    #endregion

    #region 6. Подготовка БД спеки в mysql для выгрузки в xlsx

    public static void SpecFiller(string ov11ConnStr, string testAblConnStr)
    {
        // ============================================================
        // 1. Словарь из Test_ABL: position_id -> (manufacturer, article)
        // ============================================================
        var lookup = new Dictionary<int, (string, string)>();

        using (var conn = new MySqlConnection(testAblConnStr))
        {
            conn.Open();

            string query = @"
                SELECT pipes_position_id,
                       pipes_manufacturer, pipes_article
                FROM Test_ABL
                ORDER BY id;";

            using var cmd = new MySqlCommand(query, conn);
            using var reader = cmd.ExecuteReader();

            while (reader.Read())
            {
                int key = reader.GetInt32(0);

                if (!lookup.ContainsKey(key))
                {
                    lookup[key] = (
                        reader.IsDBNull(1) ? "" : reader.GetString(1),
                        reader.IsDBNull(2) ? "" : reader.GetString(2)
                    );
                }
            }
        }
        // ============================================================
        // 2. Словарь из DBEDEQU.Equip_positions_pipes:
        //    position_id -> (description, units)
        // ============================================================
        var posLookup = new Dictionary<int, (string Description, string Units)>();

        using (var conn = new MySqlConnection(ov11ConnStr))
        {
            conn.Open();

            string query = @"
                SELECT position_id,
                       position_description, position_units
                FROM DBEDEQU.Equip_positions_pipes
                ORDER BY position_id;";

            using var cmd = new MySqlCommand(query, conn);
            using var reader = cmd.ExecuteReader();

            while (reader.Read())
            {
                int key = reader.GetInt32(0);

                if (!posLookup.ContainsKey(key))
                {
                    posLookup[key] = (
                        reader.IsDBNull(1) ? "" : reader.GetString(1),
                        reader.IsDBNull(2) ? "" : reader.GetString(2)
                    );
                }
            }
        }
        // ============================================================
        // 3. Читаем OV11, собираем toUpdate
        // ============================================================
        using (var conn = new MySqlConnection(ov11ConnStr))
        {
            conn.Open();

            var toUpdate = new List<(int Id,
                                     string Man, string Art,
                                     string Desc, string Units)>();

            string selectQuery = @"
                SELECT ID, position_id
                FROM OV11;";

            using (var cmd = new MySqlCommand(selectQuery, conn))
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    int id = reader.GetInt32(0);

                    // position_id = NULL → "не найдено" во все поля
                    if (reader.IsDBNull(1))
                    {
                        toUpdate.Add((id,
                            "не найдено", "не найдено",
                            "не найдено", "не найдено"));
                        continue;
                    }

                    int posId = reader.GetInt32(1);

                    // --- manufacturer / article из Test_ABL ---
                    string man, art;
                    if (lookup.TryGetValue(posId, out var val))
                    {
                        man = val.Item1;
                        art = val.Item2;
                    }
                    else
                    {
                        man = "не найдено";
                        art = "не найдено";
                    }

                    // --- description / units из Equip_positions_pipes ---
                    string desc, units;
                    if (posLookup.TryGetValue(posId, out var pv)) 
                    {
                        desc = pv.Description;
                        units = pv.Units;
                    }
                    else
                    {
                        desc = "не найдено";
                        units = "не найдено";
                    }

                    toUpdate.Add((id, man, art, desc, units));
                }
            }

            // ============================================================
            // 4. Обновляем OV11 по ID
            // ============================================================
            foreach (var row in toUpdate)
            {
                string updateQuery = @"
                    UPDATE OV11
                    SET pipes_manufacturer   = @man,
                        pipes_article        = @art,
                        position_description = @desc,
                        position_units       = @units
                    WHERE ID = @id;";

                using var cmd = new MySqlCommand(updateQuery, conn);
                cmd.Parameters.AddWithValue("@man", row.Man);
                cmd.Parameters.AddWithValue("@art", row.Art);
                cmd.Parameters.AddWithValue("@desc", row.Desc);
                cmd.Parameters.AddWithValue("@units", row.Units);
                cmd.Parameters.AddWithValue("@id", row.Id);
                cmd.ExecuteNonQuery();
            }
        }
    }

    #endregion

    #region 7. Создание файла xlsx со спекой
    public static void XslxMaker(string modelName)
    {
        string path = @"\\picompany.ru\pikp\Dep\DR\EN\OV\kzhukov\Project 1\спека xlsx\";
        string templatePath = Path.Combine(path, "шаблон.xlsx");
        string outputPath = Path.Combine(path, modelName + ".xlsx");

        using var workbook = new XLWorkbook(templatePath);
        var ws = workbook.Worksheet("Оригинал");
        string connStr = MakeConnectionString("testovk");

        int row = 2;
        using (var conn = new MySqlConnection(connStr))
        {
            conn.Open();

            string query = @"
            SELECT position_description,
                   Modification, WorkPressure,
                   pipes_article, pipes_manufacturer, position_units,
                   Amount
            FROM OV11
            ORDER BY ID;";

            using var cmd = new MySqlCommand(query, conn);
            using var reader = cmd.ExecuteReader();

            while (reader.Read())
            {               
                ws.Cell(row, 2).Value = reader.IsDBNull(0) ? "" : reader.GetString(0);
               
                string mod = reader.IsDBNull(1) ? "" : reader.GetString(1);
                string wp = reader.IsDBNull(2) ? "" : reader.GetString(2);
                ws.Cell(row, 3).Value = mod + wp;               
                ws.Cell(row, 4).Value = reader.IsDBNull(3) ? "" : reader.GetString(3);               
                ws.Cell(row, 5).Value = reader.IsDBNull(4) ? "" : reader.GetString(4);               
                ws.Cell(row, 6).Value = reader.IsDBNull(5) ? "" : reader.GetString(5);               
                ws.Cell(row, 7).Value = reader.IsDBNull(6) ? "" : reader.GetString(6);

                row++;
            }
        } 

        workbook.SaveAs(outputPath);
        Console.WriteLine($"Создано: {outputPath}");
    }
    #endregion
}


#region /////. В обезличенной таблице заносим position_id
//public static void InsertPosId(string DB, )
//{
//    string connstring1 = MakeConnectionString(DB);
//    var pos_index = new Dictionary<string, int?>();

//    using (MySqlConnection connection = new MySqlConnection(connstring1)) 
//    {
//        var dict = new Dictionary<string, int?>();
//        connection.Open();
//        string query1 = @"SELECT Ucode
//                        FROM DBED.OV1";

//    }

//    using (MySqlConnection conn = new MySqlConnection(connstring1))
//    {
//        conn.Open();
//        string query0 = @"SELECT position_id, 

//                                position_ftype_code,
//                                position_construction_code, 
//                                position_connector1_code, 
//                                position_connector2_code
//                        FROM DBEDEQU.Equip_positions_pipes";
//        using (MySqlCommand cmd = new MySqlCommand(query0, conn))
//        {
//            using (var reader = cmd.ExecuteReader())
//            {
//                while (reader.Read())
//                {
//                    string part1 = reader.IsDBNull(1) ? "" : reader.GetString(1);
//                    string part2 = reader.IsDBNull(2) ? "" : reader.GetString(2);
//                    string part3 = reader.IsDBNull(3) ? "" : reader.GetString(3);
//                    string part4 = reader.IsDBNull(4) ? "" : reader.GetString(4);
//                    string key = part1 + "_" + part2 + "_" + part3 + "-" + part4;
//                    int? pos_id = reader.IsDBNull(0) ? 0 : reader.GetInt32(0);
//                    pos_index[key] = pos_id;
//                }
//            }
//        }
//    }
//}
#endregion
public class MYSQL_Elements
{
    public string id { get; set; } = "werf";
    const string DBED = "DBED";
    const string DBEDEQU = "DBEDEQU";
    const string DBZones = "MainTable_Blocks"; //база данных проектов
    const string APTable = "AP_Table_wave_13"; // таблица адрессной программы  
    const string PositionsPipes = "Equip_positions_pipes"; //номенклатура всех элементов 
    const string DBZones4 = "MainTable_Blocks";

    public int WaveNumber = 13;
    public string BlockInternalGuid = "7f1f2ca9-1167-4f55-9686-5227802d642f";
}
public class AdressBrendListElements
{
    public int? id { get; set; }
    public int? GUID { get; set; }
    public string pipes_manufacturer { get; set; }
    public string pipes_article { get; set; }
    public int? pipes_position_id { get; set; }
    public string pipes_size { get; set; }
    public string pipes_modification { get; set; }
    public string pipes_workpressure { get; set; }
    public int copy_index { get; set; } //убрали пока 
}
public class TempData
{
    public string modelName = "0000-1.4";
}

