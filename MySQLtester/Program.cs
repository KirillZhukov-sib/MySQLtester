using Autodesk.Revit.DB;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.ExtendedProperties;
using MySql.Data.MySqlClient;
using System;
using System.Collections.Generic;
using System.Data;
using System.Net.WebSockets;
using System.Reflection.Emit;
using System.Runtime.Intrinsics.Arm;
using System.Transactions;
using System.Globalization;
using System.Linq;
using System.Collections.Generic;
using System.IO;

class Program
{
    static void Main()
    {
        //1. получение по маске модели WaveNumber, BlockInternalGuid, индекса БЛ по волне
        var conn1 = Solver.MakeConnectionString("DBED");
        var conn2 = Solver.MakeConnectionString("DBEDEQU");
        var conn3 = Solver.MakeConnectionString("testovk");
        var result = Solver.Get_WN_Big(conn1, conn2, "0457-2.1");
        int? wavenumber = result.wave;
        string blockinternalguid = result.guid;
        int? indexBL = result.indexBL;

        ////2. получение таблицы адресной программы элемент, код элемента, бренд
        var APList = Solver.MakeApList(blockinternalguid, conn2, wavenumber);

        ////3. получить кэш бренд листа на волну/индекс
        var BrendList = Solver.BL_Cache(conn2, indexBL);

        ////4. Корректировка изначального БЛ
        var AdressBrendLinst = Solver.Completed_BL(BrendList, APList);

        ////5. Занесение АБЛ а mysql 
        Solver.InsertData(conn3, AdressBrendLinst);

        ////6.Подготовка основы для экспорта в xlsx
        Solver.SpecFiller(conn3, conn3);

        ////7.Coздание xlsx и перенос данных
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
    public static List<(string element, string brend, int? pos_id)> MakeApList(string guid, string DB, int? wavenumber) //перебить на словарь?
    {
        if (!wavenumber.HasValue)
            throw new ArgumentNullException(nameof(wavenumber), "Для блока не найден номер волны.");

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

            string wave = wavenumber.Value.ToString();

            string query1 = $@"SELECT * 
                            FROM DBEDEQU.AP_Table_wave_{wave} 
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
                            element = System.Text.RegularExpressions.Regex.Replace(element, @"^[0-9]+_", "");
                            string brend = reader.IsDBNull(i) ? "нет производителя" : reader.GetString(i);
                            int? indexpos = pos_index.TryGetValue(element, out var foundPos) ? foundPos : 0;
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
                    while (reader.Read())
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
    public static List<AdressBrendListElements> Completed_BL(
    List<AdressBrendListElements> BLcache,
    List<(string element, string brend, int? pos_id)> AP)
    {
        var brandsByPosition = AP
            .Where(x => x.pos_id.GetValueOrDefault() != 0
                && !string.IsNullOrWhiteSpace(x.brend)
                && x.brend != "нет производителя")
            .GroupBy(x => x.pos_id.GetValueOrDefault())
            .ToDictionary(
                group => group.Key,
                group => new HashSet<string>(
                    group.Select(x => x.brend),
                    StringComparer.Ordinal));

        return BLcache
            .Where(item =>
                !brandsByPosition.TryGetValue(
                    item.pipes_position_id.GetValueOrDefault(),
                    out var allowedBrands)
                || allowedBrands.Contains(item.pipes_manufacturer))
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
        // Безопасное получение строкового значения из БД
        string ReadString(MySqlDataReader reader, int index)
        {
            return reader.IsDBNull(index)
                ? ""
                : Convert.ToString(
                    reader.GetValue(index),
                    CultureInfo.InvariantCulture) ?? "";
        }

        // ============================================================
        // 1. Словарь производителей и артикулов из Test_ABL
        // ============================================================

        var lookup = new Dictionary<int, (string Man, string Art)>();

        using (var conn = new MySqlConnection(testAblConnStr))
        {
            conn.Open();

            string query = @"
            SELECT pipes_position_id,
                   pipes_manufacturer,
                   pipes_article
            FROM testovk.Test_ABL
            ORDER BY id;";

            using var cmd = new MySqlCommand(query, conn);
            using var reader = cmd.ExecuteReader();

            while (reader.Read())
            {
                if (reader.IsDBNull(0))
                    continue;

                int key = reader.GetInt32(0);

                if (!lookup.ContainsKey(key))
                {
                    lookup[key] = (
                        ReadString(reader, 1),
                        ReadString(reader, 2)
                    );
                }
            }
        }

        // ============================================================
        // 2. Словарь наименований и единиц измерения
        // ============================================================

        var posLookup = new Dictionary<int, (string Name, string Units)>();

        using (var conn = new MySqlConnection(ov11ConnStr))
        {
            conn.Open();

            string query = @"
            SELECT position_id,
                   position_name,
                   position_units
            FROM DBEDEQU.Equip_positions_pipes
            ORDER BY position_id;";

            using var cmd = new MySqlCommand(query, conn);
            using var reader = cmd.ExecuteReader();

            while (reader.Read())
            {
                if (reader.IsDBNull(0))
                    continue;

                int key = reader.GetInt32(0);

                if (!posLookup.ContainsKey(key))
                {
                    posLookup[key] = (
                        ReadString(reader, 1),
                        ReadString(reader, 2)
                    );
                }
            }
        }

        // ============================================================
        // 3. Словарь дюймовых размеров
        // pipe_armature_model -> pipe_size_inches
        // ============================================================

        var sizeLookup = new Dictionary<int, string>();

        using (var conn = new MySqlConnection(ov11ConnStr))
        {
            conn.Open();

            string query = @"
            SELECT pipe_armature_model,
                   pipe_size_inches
            FROM DBEDEQU.sup_Equip_pipes_sizes
            WHERE pipe_armature_model > 0;";

            using var cmd = new MySqlCommand(query, conn);
            using var reader = cmd.ExecuteReader();

            while (reader.Read())
            {
                if (reader.IsDBNull(0) || reader.IsDBNull(1))
                    continue;

                int key = reader.GetInt32(0);

                string inches = ReadString(reader, 1).Trim();

                if (string.IsNullOrWhiteSpace(inches))
                    continue;

                if (sizeLookup.TryGetValue(key, out var existing)
                    && existing != inches)
                {
                    throw new InvalidOperationException(
                        $"Для pipe_armature_model = {key} " +
                        "найдено несколько разных дюймовых размеров.");
                }

                sizeLookup[key] = inches;
            }
        }

        // ============================================================
        // 4. Синхронизация OV11 с OV1
        // ============================================================

        using (var conn = new MySqlConnection(ov11ConnStr))
        {
            conn.Open();

            using var transaction = conn.BeginTransaction(
                System.Data.IsolationLevel.RepeatableRead);

            RefreshOv11(conn, transaction);

            // RowId имеет тип BIGINT UNSIGNED, поэтому используем ulong

            var toUpdate = new List<(
                ulong RowId,
                string Man,
                string Art,
                string Desc,
                string Units)>();

            string selectQuery = @"
            SELECT RowId,
                   PositionID,
                   `Size`,
                   Modification,
                   WorkPressure,
                   WipCode
            FROM testovk.OV11;";

            using (var cmd = new MySqlCommand(
                selectQuery, conn, transaction))
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    ulong rowId = reader.GetUInt64(0);

                    string wipCode = ReadString(reader, 5);

                    // Если PositionID отсутствует

                    if (reader.IsDBNull(1))
                    {
                        toUpdate.Add((
                            rowId,
                            "не найдено",
                            "не найдено",
                            "не найдено",
                            "не найдено"));

                        continue;
                    }

                    int posId = reader.GetInt32(1);

                    string size = ReadString(reader, 2);
                    string modification = ReadString(reader, 3);
                    string workPressure = ReadString(reader, 4);

                    // --------------------------------------------
                    // 4.1. Производитель и артикул
                    // --------------------------------------------

                    string man = "не найдено";
                    string art = "не найдено";

                    if (lookup.TryGetValue(posId, out var val))
                    {
                        man = val.Man;
                        art = val.Art;
                    }

                    // --------------------------------------------
                    // 4.2. Наименование и единицы измерения
                    // --------------------------------------------

                    string desc = "не найдено";
                    string units = "не найдено";

                    if (posLookup.TryGetValue(posId, out var pv))
                    {
                        desc = pv.Name;
                        units = pv.Units;

                        // ----------------------------------------
                        // 4.3. Получение дюймового размера
                        // ----------------------------------------

                        string sizeInches = "";

                        if (desc.Contains("$size_inches$"))
                        {
                            if (int.TryParse(
                                    size.Trim(),
                                    NumberStyles.Integer,
                                    CultureInfo.InvariantCulture,
                                    out int numericSize)
                                && sizeLookup.TryGetValue(
                                    numericSize,
                                    out var inches))
                            {
                                sizeInches = inches;
                            }
                            else
                            {
                                sizeInches =
                                    $"[размер {size} не найден]";

                                Console.WriteLine(
                                    $"Не найден дюймовый размер: " +
                                    $"RowId = {rowId}, " +
                                    $"WipCode = {wipCode}, " +
                                    $"Size = {size}");
                            }
                        }

                        // ----------------------------------------
                        // 4.4. Замена ключей в position_name
                        // ----------------------------------------

                        desc = desc
                            .Replace("$size$", size)
                            .Replace("$modification$", modification)
                            .Replace("$nominal_pressure$", workPressure)
                            .Replace("$size_inches$", sizeInches);
                    }

                    // Добавляем данные для обновления по RowId

                    toUpdate.Add((
                        rowId,
                        man,
                        art,
                        desc,
                        units));
                }
            }

            // ========================================================
            // 5. Обновление OV11 исключительно по RowId
            // ========================================================

            const string updateQuery = @"
            UPDATE testovk.OV11
            SET pipes_manufacturer   = @man,
                pipes_article        = @art,
                position_description = @desc,
                position_units       = @units
            WHERE RowId = @rowId;";

            using (var upd = new MySqlCommand(
                updateQuery, conn, transaction))
            {
                upd.Parameters.Add("@man", MySqlDbType.VarChar);
                upd.Parameters.Add("@art", MySqlDbType.VarChar);
                upd.Parameters.Add("@desc", MySqlDbType.Text);
                upd.Parameters.Add("@units", MySqlDbType.VarChar);
                upd.Parameters.Add("@rowId", MySqlDbType.UInt64);

                foreach (var row in toUpdate)
                {
                    upd.Parameters["@man"].Value = row.Man;
                    upd.Parameters["@art"].Value = row.Art;
                    upd.Parameters["@desc"].Value = row.Desc;
                    upd.Parameters["@units"].Value = row.Units;
                    upd.Parameters["@rowId"].Value = row.RowId;

                    upd.ExecuteNonQuery();
                }
            }

            transaction.Commit();

            Console.WriteLine(
                $"Обработка OV11 завершена. " +
                $"Обработано записей: {toUpdate.Count}");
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
        int exportedCount = 0;

        // Безопасное получение строковых значений
        string ReadString(MySqlDataReader reader, int index)
        {
            return reader.IsDBNull(index)
                ? ""
                : Convert.ToString(
                    reader.GetValue(index),
                    CultureInfo.InvariantCulture) ?? "";
        }

        // ============================================================
        // 1. Справочник главных групп и подгрупп систем
        // ============================================================

        var systemLookup = new Dictionary<string, (
            string Group,
            string SubGroup,
            uint GroupOrder,
            uint SubGroupOrder,
            int SubGroupId)>(StringComparer.OrdinalIgnoreCase);

        using (var conn = new MySqlConnection(connStr))
        {
            conn.Open();

            string query = @"
            SELECT
                sysglobal_pipe_name,
                syspart_pipe_name,
                sysglobal_pipe_order,
                syspart_pipe_order,
                syspart_pipe_id,
                syspart_pipe_code
            FROM DBEDCLC.system_pipes_parts
            ORDER BY
                sysglobal_pipe_order,
                syspart_pipe_order,
                syspart_pipe_id;";

            using var cmd = new MySqlCommand(query, conn);
            using var reader = cmd.ExecuteReader();

            while (reader.Read())
            {
                string group = ReadString(reader, 0).Trim();
                string subGroup = ReadString(reader, 1).Trim();

                uint groupOrder = reader.IsDBNull(2)
                    ? uint.MaxValue
                    : reader.GetUInt32(2);

                uint subGroupOrder = reader.IsDBNull(3)
                    ? uint.MaxValue
                    : reader.GetUInt32(3);

                int subGroupId = reader.GetInt32(4);

                string systemCodes = ReadString(reader, 5);

                string[] codes = systemCodes.Split(
                    new[] { ',' },
                    StringSplitOptions.RemoveEmptyEntries);

                foreach (string code in codes)
                {
                    string systemName = code.Trim();

                    if (string.IsNullOrWhiteSpace(systemName))
                        continue;

                    // Проверяем повторение систем
                    if (systemLookup.TryGetValue(
                            systemName, out var existing)
                        && (existing.Group != group
                            || existing.SubGroup != subGroup))
                    {
                        throw new InvalidOperationException(
                            $"Система '{systemName}' относится " +
                            $"к нескольким подгруппам. " +
                            $"Первая: '{existing.SubGroup}'. " +
                            $"Вторая: '{subGroup}'.");
                    }

                    systemLookup[systemName] = (
                        group,
                        subGroup,
                        groupOrder,
                        subGroupOrder,
                        subGroupId);
                }
            }
        }

        Console.WriteLine(
            $"Загружено кодов систем: {systemLookup.Count}");

        // ============================================================
        // 2. Справочник категорий по PositionID
        //
        // PositionID -> (CategoryId, CategoryName)
        // ============================================================

        var categoryLookup = new Dictionary<int, (
            int CategoryId,
            string CategoryName)>();

        using (var conn = new MySqlConnection(connStr))
        {
            conn.Open();

            string query = @"
            SELECT
                id,
                pipe_category_name,
                position_id
            FROM testovk.Categories_pipes_parts
            ORDER BY id;";

            using var cmd = new MySqlCommand(query, conn);
            using var reader = cmd.ExecuteReader();

            while (reader.Read())
            {
                int categoryId = reader.GetInt32(0);

                string categoryName =
                    ReadString(reader, 1).Trim();

                string positionIds =
                    ReadString(reader, 2);

                // Например:
                // "71, 143, 144, 147, 148, 184"
                //
                // Разбиваем перечень на отдельные PositionID

                string[] positions = positionIds.Split(
                    new[] { ',' },
                    StringSplitOptions.RemoveEmptyEntries);

                foreach (string position in positions)
                {
                    string value = position.Trim();

                    if (string.IsNullOrWhiteSpace(value))
                        continue;

                    // Преобразуем строку в INT
                    if (!int.TryParse(
                            value,
                            NumberStyles.Integer,
                            CultureInfo.InvariantCulture,
                            out int positionId))
                    {
                        throw new InvalidOperationException(
                            $"Некорректный PositionID: '{value}'. " +
                            $"Категория: '{categoryName}'.");
                    }

                    // Проверяем, не относится ли один PositionID
                    // одновременно к нескольким категориям

                    if (categoryLookup.TryGetValue(
                            positionId, out var existing)
                        && existing.CategoryId != categoryId)
                    {
                        throw new InvalidOperationException(
                            $"PositionID = {positionId} " +
                            $"относится к нескольким категориям. " +
                            $"Первая: '{existing.CategoryName}'. " +
                            $"Вторая: '{categoryName}'.");
                    }

                    categoryLookup[positionId] = (
                        categoryId,
                        categoryName);
                }
            }
        }

        Console.WriteLine(
            $"Загружено PositionID для категорий: " +
            $"{categoryLookup.Count}");

        // ============================================================
        // 3. Получение элементов из OV11
        // ============================================================

        var elements = new List<(
            int Id,
            int? PositionId,
            string SystemName,
            string Description,
            string Article,
            string Manufacturer,
            string Units,
            decimal Amount)>();

        using (var conn = new MySqlConnection(connStr))
        {
            conn.Open();

            string query = @"
            SELECT
                ID,
                PositionID,
                SystemName,
                position_description,
                pipes_article,
                pipes_manufacturer,
                position_units,
                Amount
            FROM testovk.OV11
            WHERE PositionID NOT IN (
                159, 160, 164, 165, 168, 171
            )
            OR PositionID IS NULL
            ORDER BY ID, RowId;";

            using var cmd = new MySqlCommand(query, conn);
            using var reader = cmd.ExecuteReader();

            while (reader.Read())
            {
                int id = reader.GetInt32(0);

                int? positionId = reader.IsDBNull(1)
                    ? (int?)null
                    : reader.GetInt32(1);

                string systemName = ReadString(reader, 2).Trim();
                string description = ReadString(reader, 3);
                string article = ReadString(reader, 4);
                string manufacturer = ReadString(reader, 5);
                string units = ReadString(reader, 6);

                // Amount имеет тип VARCHAR(45)
                // Преобразуем в decimal для суммирования

                string amountString = ReadString(reader, 7)
                    .Trim()
                    .Replace(",", ".");

                if (!decimal.TryParse(
                        amountString,
                        NumberStyles.AllowLeadingSign |
                        NumberStyles.AllowDecimalPoint,
                        CultureInfo.InvariantCulture,
                        out decimal amount))
                {
                    throw new InvalidOperationException(
                        $"Некорректное значение Amount. " +
                        $"ID = {id}, " +
                        $"PositionID = {positionId}, " +
                        $"Система = {systemName}, " +
                        $"Amount = '{amountString}'");
                }

                elements.Add((
                    id,
                    positionId,
                    systemName,
                    description,
                    article,
                    manufacturer,
                    units,
                    amount));
            }
        }

        // ============================================================
        // 4. Назначение группы, подгруппы и категории
        // ============================================================

        var classifiedElements = elements
            .Select(element => new
            {
                Element = element,

                // Главная группа и подгруппа

                Section = systemLookup.TryGetValue(
                    element.SystemName, out var section)

                    ? section

                    : (
                        Group: "",
                        SubGroup: "",
                        GroupOrder: uint.MaxValue,
                        SubGroupOrder: uint.MaxValue,
                        SubGroupId: int.MaxValue
                    ),

                // Категория по PositionID

                Category = element.PositionId.HasValue
                    && categoryLookup.TryGetValue(
                        element.PositionId.Value,
                        out var category)

                    ? (
                        CategoryId: category.CategoryId,
                        CategoryName: category.CategoryName,
                        IsFound: true
                    )

                    : (
                        CategoryId: int.MaxValue,
                        CategoryName: "Без категории",
                        IsFound: false
                    )
            })
            .ToList();

        // ============================================================
        // 5. Вспомогательный метод записи заголовков
        //
        // level = 1 — главная группа
        // level = 2 — подгруппа
        // level = 3 — категория
        // ============================================================

        void WriteHeader(string header, int level)
        {
            var cell = ws.Cell(row, 2);

            cell.Value = header;

            cell.Style.Font.Bold = true;
            cell.Style.Font.Italic = false;
            cell.Style.Font.Underline =
                XLFontUnderlineValues.None;

            cell.Style.Alignment.WrapText = true;
            cell.Style.Alignment.Horizontal =
                XLAlignmentHorizontalValues.Left;

            switch (level)
            {
                case 1:
                    // Главный заголовок
                    cell.Style.Font.FontSize = 12;
                    cell.Style.Alignment.Indent = 0;
                    break;

                case 2:
                    // Подгруппа системы
                    cell.Style.Font.FontSize = 11;
                    cell.Style.Font.Italic = true;
                    cell.Style.Alignment.Indent = 1;
                    break;

                case 3:
                    // Категория оборудования и материалов
                    cell.Style.Font.FontSize = 11;
                    cell.Style.Font.Underline =
                        XLFontUnderlineValues.Single;
                    cell.Style.Alignment.Indent = 2;
                    break;
            }

            // Остальные колонки заголовка оставляем пустыми
            for (int column = 3; column <= 7; column++)
            {
                ws.Cell(row, column).Value = "";
            }

            row++;
        }

        // ============================================================
        // 6. Объединение и запись элементов
        // ============================================================

        void WriteElements(IEnumerable<(
            int Id,
            int? PositionId,
            string SystemName,
            string Description,
            string Article,
            string Manufacturer,
            string Units,
            decimal Amount)> source)
        {
            // Группировка по наименованию и артикулу
            // внутри текущей категории

            var groupedElements = source
                .GroupBy(x => (
                    x.Description,
                    x.Article))
                .OrderBy(g => g.Min(x => x.Id))
                .ThenBy(g => g.Key.Description)
                .ThenBy(g => g.Key.Article);

            foreach (var group in groupedElements)
            {
                string description = group.Key.Description;
                string article = group.Key.Article;

                // Суммируем количество
                decimal totalAmount = group.Sum(x => x.Amount);

                // Производители

                var manufacturers = group
                    .Select(x => x.Manufacturer)
                    .Where(x => !string.IsNullOrWhiteSpace(x))
                    .Distinct()
                    .ToList();

                // Единицы измерения

                var unitsList = group
                    .Select(x => x.Units)
                    .Where(x => !string.IsNullOrWhiteSpace(x))
                    .Distinct()
                    .ToList();

                string manufacturer =
                    manufacturers.FirstOrDefault() ?? "";

                string units =
                    unitsList.FirstOrDefault() ?? "";

                // Проверяем различия производителей
                // и единиц измерения

                if (manufacturers.Count > 1 || unitsList.Count > 1)
                {
                    Console.WriteLine(
                        $"Внимание! Различаются производители " +
                        $"или единицы измерения. " +
                        $"Наименование: {description}, " +
                        $"Артикул: {article}");
                }

                // Записываем элементы в Excel

                ws.Cell(row, 2).Value = description;
                ws.Cell(row, 3).Value = "---";
                ws.Cell(row, 4).Value = article;
                ws.Cell(row, 5).Value = manufacturer;
                ws.Cell(row, 6).Value = units;
                ws.Cell(row, 7).Value = (double)totalAmount;

                // Числовой формат без лишней запятой
                ws.Cell(row, 7).Style.NumberFormat.Format =
                    "General";

                // Обычное начертание элементов
                ws.Cell(row, 2).Style.Font.Bold = false;
                ws.Cell(row, 2).Style.Font.Italic = false;
                ws.Cell(row, 2).Style.Font.Underline =
                    XLFontUnderlineValues.None;

                row++;
                exportedCount++;
            }
        }

        // ============================================================
        // 7. Формирование главных групп
        // ============================================================

        var mainGroups = classifiedElements

            .Where(x =>
                !string.IsNullOrWhiteSpace(x.Section.Group)
                && !string.IsNullOrWhiteSpace(x.Section.SubGroup))

            .GroupBy(x => x.Section.Group)

            // Порядок главных групп
            .OrderBy(g => g.Min(x => x.Section.GroupOrder))

            .ThenBy(g => g.Min(x => x.Section.SubGroupId))

            .ThenBy(g => g.Key);

        string ToRoman(int number)
        {
            var romanNumbers = new (int Value, string Symbol)[]
            {
                (1000, "M"),(900,  "CM"),(500,  "D"),(400,  "CD"),(100,  "C"),
                (90,   "XC"),(50,   "L"),(40,   "XL"),(10,   "X"),
                (9,    "IX"),(5,    "V"),(4,    "IV"),(1,    "I")
            };

            string result = "";

            foreach (var item in romanNumbers)
            {
                while (number >= item.Value)
                {
                    result += item.Symbol;
                    number -= item.Value;
                }
            }

            return result;
        }
        // ============================================================
        // 8. Запись трёх уровней заголовков
        // ============================================================

        // Счётчик главных групп
        int mainGroupNumber = 1;

        foreach (var mainGroup in mainGroups)
        {
            // --------------------------------------------------------
            // УРОВЕНЬ 1. Главный заголовок с римской нумерацией
            // --------------------------------------------------------

            WriteHeader(
                $"{ToRoman(mainGroupNumber)}. {mainGroup.Key}", 1);

            mainGroupNumber++;

            // Нумерация подгрупп начинается заново
            // для каждой главной группы

            int subGroupNumber = 1;

            var subGroups = mainGroup
                .GroupBy(x => x.Section.SubGroup)
                .OrderBy(g => g.Min(
                    x => x.Section.SubGroupOrder))
                .ThenBy(g => g.Min(
                    x => x.Section.SubGroupId))
                .ThenBy(g => g.Key);

            foreach (var subGroup in subGroups)
            {
                // ----------------------------------------------------
                // УРОВЕНЬ 2. Подгруппа с обычной нумерацией
                // ----------------------------------------------------

                WriteHeader(
                    $"{subGroupNumber}. {subGroup.Key}", 2);

                subGroupNumber++;

                // Формируем категории внутри подгруппы

                var categories = subGroup
                    .GroupBy(x => (
                        x.Category.CategoryId,
                        x.Category.CategoryName,
                        x.Category.IsFound))

                    .OrderBy(g => !g.Key.IsFound)

                    .ThenBy(g => g.Key.CategoryId)

                    .ThenBy(g => g.Key.CategoryName);

                foreach (var category in categories)
                {
                    // ------------------------------------------------
                    // УРОВЕНЬ 3. Категория без нумерации
                    // ------------------------------------------------

                    WriteHeader(
                        category.Key.CategoryName, 3);

                    // Объединяем и записываем элементы

                    WriteElements(
                        category.Select(x => x.Element));
                }
            }
        }

        // ============================================================
        // 9. Запись элементов без группы
        // ============================================================

        var ungroupedElements = classifiedElements
            .Where(x =>
                string.IsNullOrWhiteSpace(x.Section.Group)
                || string.IsNullOrWhiteSpace(x.Section.SubGroup))
            .Select(x => x.Element)
            .ToList();

        if (ungroupedElements.Count > 0)
        {
            WriteHeader("Без группы", 1);

            WriteElements(ungroupedElements);

            Console.WriteLine(
                $"Исходных элементов без группы: " +
                $"{ungroupedElements.Count}");

            // Выводим ненайденные имена систем

            var unknownSystems = ungroupedElements
                .Select(x => string.IsNullOrWhiteSpace(x.SystemName)
                    ? "[пустое имя системы]"
                    : x.SystemName)
                .Distinct()
                .OrderBy(x => x);

            foreach (string system in unknownSystems)
            {
                Console.WriteLine(
                    $"Не найдена группа для системы: {system}");
            }
        }

        // ============================================================
        // 10. Диагностика элементов без категории
        // ============================================================

        var unknownCategories = classifiedElements
            .Where(x => !x.Category.IsFound)
            .ToList();

        Console.WriteLine(
            $"Исходных элементов без категории: " +
            $"{unknownCategories.Count}");

        var unknownPositionIds = unknownCategories
            .Select(x => x.Element.PositionId)
            .Distinct()
            .OrderBy(x => x);

        foreach (var positionId in unknownPositionIds)
        {
            Console.WriteLine(
                $"Не найдена категория для PositionID: " +
                $"{positionId?.ToString() ?? "NULL"}");
        }

        // ============================================================
        // 11. Сохранение файла Excel
        // ============================================================

        workbook.SaveAs(outputPath);

        Console.WriteLine($"Создано: {outputPath}");

        Console.WriteLine(
            $"Исходных элементов для экспорта: " +
            $"{elements.Count}");

        Console.WriteLine(
            $"Экспортировано объединённых позиций: " +
            $"{exportedCount}");

        Console.WriteLine(
            $"Всего строк с заголовками: {row - 2}");
    }

    #endregion


    #region 8. Синхронизация с первчиной таблицей OV1
    private static void RefreshOv11(
    MySqlConnection conn,
    MySqlTransaction transaction)
    {
        // ============================================================
        // 1. Добавление и обновление элементов по RowId
        // ============================================================

        const string upsertSql = @"
        INSERT INTO testovk.OV11 (
            RowId,
            FamilyName,
            Ucode,
            PositionID,
            FuncGroup,
            FuncTypes,
            Modification,
            `Order`,
            WorkPressure,
            `Size`,
            SystemName,
            Amount,
            Section,
            Part,
            ID,
            Sorting,
            WipCode,
            `Level`,
            DataHash,
            LastModified,
            LastModifiedBy,
            ProjectName,
            BlockShortCode,
            BlockInternalGuid
        )
        SELECT
            src.RowId,
            src.FamilyName,
            src.Ucode,
            src.PositionID,
            src.FuncGroup,
            src.FuncTypes,
            src.Modification,
            src.`Order`,
            src.WorkPressure,
            src.`Size`,
            src.SystemName,
            src.Amount,
            src.Section,
            src.Part,
            src.ID,
            src.Sorting,
            src.WipCode,
            src.`Level`,
            src.DataHash,
            src.LastModified,
            src.LastModifiedBy,
            src.ProjectName,
            src.BlockShortCode,
            src.BlockInternalGuid
        FROM DBED.OV1 AS src

        ON DUPLICATE KEY UPDATE
            FamilyName        = src.FamilyName,
            Ucode             = src.Ucode,
            PositionID        = src.PositionID,
            FuncGroup         = src.FuncGroup,
            FuncTypes         = src.FuncTypes,
            Modification      = src.Modification,
            `Order`           = src.`Order`,
            WorkPressure      = src.WorkPressure,
            `Size`            = src.`Size`,
            SystemName        = src.SystemName,
            Amount            = src.Amount,
            Section           = src.Section,
            Part              = src.Part,
            ID                = src.ID,
            Sorting           = src.Sorting,
            WipCode           = src.WipCode,
            `Level`           = src.`Level`,
            DataHash          = src.DataHash,
            LastModified      = src.LastModified,
            LastModifiedBy    = src.LastModifiedBy,
            ProjectName       = src.ProjectName,
            BlockShortCode    = src.BlockShortCode,
            BlockInternalGuid = src.BlockInternalGuid;";

        using (var upsertCmd = new MySqlCommand(
            upsertSql, conn, transaction))
        {
            upsertCmd.ExecuteNonQuery();
        }

        // ============================================================
        // 2. Удаление элементов, отсутствующих в OV1
        // ============================================================

        const string deleteSql = @"
        DELETE dst
        FROM testovk.OV11 AS dst
        LEFT JOIN DBED.OV1 AS src
            ON src.RowId = dst.RowId
        WHERE src.RowId IS NULL;";

        using (var deleteCmd = new MySqlCommand(
            deleteSql, conn, transaction))
        {
            int deleted = deleteCmd.ExecuteNonQuery();

            Console.WriteLine(
                $"Удалено неактуальных элементов: {deleted}");
        }

        Console.WriteLine(
            "Синхронизация OV1 и OV11 завершена.");
    }
    #endregion
}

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

