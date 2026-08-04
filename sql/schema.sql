-- ============================================================
-- FleetMind-CN V1
-- SQLite 数据库核心表结构
-- ============================================================

-- SQLite 默认不会自动启用外键，
-- 每次连接数据库时都需要开启。
PRAGMA foreign_keys = ON;


-- ============================================================
-- 1. 驾驶员表
-- 只保存能够明确识别的单个驾驶员。
-- 多人驾驶记录不会被强行拆分到这张表中。
-- ============================================================

CREATE TABLE IF NOT EXISTS drivers (
    driver_id INTEGER PRIMARY KEY AUTOINCREMENT,

    driver_name TEXT NOT NULL
        CHECK (length(trim(driver_name)) > 0),

    status TEXT NOT NULL DEFAULT 'active'
        CHECK (status IN ('active', 'inactive')),

    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,

    -- 当前数据中暂时用姓名识别驾驶员。
    -- 后面有正式员工编号时可以增加 driver_code。
    CONSTRAINT uq_drivers_name
        UNIQUE (driver_name)
);


-- ============================================================
-- 2. 车辆表
-- 一辆车在车辆主表中只能出现一次。
-- 驾驶员不直接保存在车辆表中，避免司机更换后覆盖历史。
-- ============================================================

CREATE TABLE IF NOT EXISTS vehicles (
    vehicle_id INTEGER PRIMARY KEY AUTOINCREMENT,

    vehicle_plate TEXT NOT NULL
        CHECK (length(trim(vehicle_plate)) > 0),

    energy_type TEXT
        CHECK (
            energy_type IS NULL
            OR energy_type IN ('diesel', 'lng', 'electric', 'other')
        ),

    status TEXT NOT NULL DEFAULT 'active'
        CHECK (status IN ('active', 'inactive')),

    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,

    CONSTRAINT uq_vehicles_plate
        UNIQUE (vehicle_plate)
);


-- ============================================================
-- 3. 月度人车关系表
--
-- 一行表示：
-- 某辆车在某年某月对应的驾驶员情况。
--
-- 两个重要约束：
-- 1. 同一辆车同一个月只能有一条人车关系；
-- 2. 能明确识别的同一驾驶员同一个月最多驾驶一辆车。
-- ============================================================

CREATE TABLE IF NOT EXISTS driver_vehicle_assignments (
    assignment_id INTEGER PRIMARY KEY AUTOINCREMENT,

    vehicle_id INTEGER NOT NULL,

    -- 多人驾驶、疑似多人驾驶或无法确认时允许为空。
    driver_id INTEGER,

    year INTEGER NOT NULL
        CHECK (year BETWEEN 2000 AND 2100),

    month INTEGER NOT NULL
        CHECK (month BETWEEN 1 AND 12),

    -- 保留 CSV 中原始驾驶员文本。
    -- 例如：张三、张三/李四、张三李四。
    driver_name_raw TEXT,

    driver_status TEXT NOT NULL DEFAULT 'single'
        CHECK (
            driver_status IN (
                'single',
                'multiple',
                'suspected_multiple',
                'missing',
                'unknown'
            )
        ),

    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,

    -- 同一辆车同一个月只能有一条驾驶员记录。
    CONSTRAINT uq_assignment_vehicle_month
        UNIQUE (vehicle_id, year, month),

    -- 同一名明确驾驶员同一个月最多对应一辆车。
    -- SQLite 允许多个 NULL，因此多人或未知驾驶员不会冲突。
    CONSTRAINT uq_assignment_driver_month
        UNIQUE (driver_id, year, month),

    CONSTRAINT fk_assignment_vehicle
        FOREIGN KEY (vehicle_id)
        REFERENCES vehicles (vehicle_id)
        ON UPDATE CASCADE
        ON DELETE RESTRICT,

    CONSTRAINT fk_assignment_driver
        FOREIGN KEY (driver_id)
        REFERENCES drivers (driver_id)
        ON UPDATE CASCADE
        ON DELETE RESTRICT
);


-- ============================================================
-- 4. 月度经营记录表
--
-- 一行表示：
-- 一辆车在某年某月的一份经营记录。
--
-- 金额统一存储为“分”，避免 SQLite 浮点数误差。
-- 例如：1234.56 元存储为 123456 分。
-- ============================================================

CREATE TABLE IF NOT EXISTS monthly_operations (
    operation_id INTEGER PRIMARY KEY AUTOINCREMENT,

    assignment_id INTEGER NOT NULL UNIQUE,

    -- ------------------------------
    -- 趟数和里程
    -- ------------------------------

    long_trip_count INTEGER
        CHECK (
            long_trip_count IS NULL
            OR long_trip_count >= 0
        ),

    short_trip_count INTEGER
        CHECK (
            short_trip_count IS NULL
            OR short_trip_count >= 0
        ),

    total_mileage_km REAL
        CHECK (
            total_mileage_km IS NULL
            OR total_mileage_km >= 0
        ),

    -- ------------------------------
    -- 收入明细
    -- 旧模板没有明细时允许为 NULL，
    -- NULL 表示“原表未提供”，不代表金额为 0。
    -- ------------------------------

    freight_income_cents INTEGER,
    overweight_storage_income_cents INTEGER,
    document_exchange_income_cents INTEGER,
    loading_unloading_income_cents INTEGER,
    unpacking_income_cents INTEGER,
    container_demurrage_income_cents INTEGER,
    container_repair_income_cents INTEGER,
    special_return_income_cents INTEGER,
    container_washing_income_cents INTEGER,
    weighing_income_cents INTEGER,
    other_income_cents INTEGER,

    income_total_source_cents INTEGER,
    income_total_calculated_cents INTEGER,

    -- 后续经营分析统一使用这个字段。
    income_total_for_analysis_cents INTEGER
        CHECK (
            income_total_for_analysis_cents IS NULL
            OR income_total_for_analysis_cents >= 0
        ),

    -- ------------------------------
    -- 支出明细
    -- ------------------------------

    annual_inspection_cents INTEGER,
    toll_cents INTEGER,
    reimbursement_cents INTEGER,

    actual_energy_liters REAL,
    actual_energy_cost_cents INTEGER,
    approved_energy_liters REAL,

    repair_cents INTEGER,
    tire_cents INTEGER,

    insurance_package_cents INTEGER,
    parking_allocation_cents INTEGER,

    wage_cents INTEGER,
    social_security_cents INTEGER,

    expense_total_source_cents INTEGER,
    expense_total_calculated_cents INTEGER,
    expense_total_for_analysis_cents INTEGER,

    -- ------------------------------
    -- 原始值和 Python 重算值
    -- 用于继续保留 V0 的质量验收结果。
    -- ------------------------------

    profit_source_cents INTEGER,
    profit_calculated_cents INTEGER,

    profit_margin_source REAL,
    profit_margin_calculated REAL,

    -- ------------------------------
    -- 数据来源与质量信息
    -- ------------------------------

    template_stage TEXT
        CHECK (
            template_stage IS NULL
            OR template_stage IN (
                'legacy',
                'detail_v1',
                'detail_v2'
            )
        ),

    source_file TEXT,
    source_sheet TEXT,
    source_row INTEGER,

    data_quality_flags TEXT,

    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,

    CONSTRAINT fk_operation_assignment
        FOREIGN KEY (assignment_id)
        REFERENCES driver_vehicle_assignments (assignment_id)
        ON UPDATE CASCADE
        ON DELETE RESTRICT
);


-- ============================================================
-- 5. 查询索引
-- 提高按车辆、驾驶员和月份查询时的速度。
-- ============================================================

CREATE INDEX IF NOT EXISTS idx_assignments_year_month
    ON driver_vehicle_assignments (year, month);

CREATE INDEX IF NOT EXISTS idx_assignments_vehicle
    ON driver_vehicle_assignments (vehicle_id);

CREATE INDEX IF NOT EXISTS idx_assignments_driver
    ON driver_vehicle_assignments (driver_id);

CREATE INDEX IF NOT EXISTS idx_operations_assignment
    ON monthly_operations (assignment_id);