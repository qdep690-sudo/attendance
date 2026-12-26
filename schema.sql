-- Safe to run more than once, including after the earlier schema.
CREATE TABLE IF NOT EXISTS attendance_punches (
    id            BIGSERIAL PRIMARY KEY,
    device_emp_no TEXT        NOT NULL,
    device_name   TEXT,
    punch_time    TIMESTAMPTZ NOT NULL,
    punch_type    TEXT        NOT NULL,
    serial_no     BIGINT      NOT NULL,
    UNIQUE (serial_no, punch_time)
);
ALTER TABLE attendance_punches ADD COLUMN IF NOT EXISTS added_by  TEXT;  -- set for manual records
ALTER TABLE attendance_punches ADD COLUMN IF NOT EXISTS voided_by TEXT;  -- removed, but kept for history
ALTER TABLE attendance_punches ADD COLUMN IF NOT EXISTS note      TEXT;
CREATE SEQUENCE IF NOT EXISTS manual_serial;

CREATE TABLE IF NOT EXISTS users (
    id            SERIAL PRIMARY KEY,
    emp_code      TEXT NOT NULL UNIQUE,   -- login ID
    name          TEXT NOT NULL,
    role          TEXT NOT NULL CHECK (role IN ('employee', 'intern', 'admin')),
    device_emp_no TEXT UNIQUE,            -- Employee ID on the device
    password_hash TEXT NOT NULL,
    active        BOOLEAN NOT NULL DEFAULT TRUE,
    failed_logins INT NOT NULL DEFAULT 0,
    locked_until  TIMESTAMPTZ
);

CREATE TABLE IF NOT EXISTS daily_tasks (
    id              BIGSERIAL PRIMARY KEY,
    user_id         INT         NOT NULL REFERENCES users(id),
    task_date       DATE        NOT NULL,
    tasks_completed TEXT        NOT NULL,
    blockers        TEXT,
    created_at      TIMESTAMPTZ NOT NULL DEFAULT now(),
    updated_at      TIMESTAMPTZ NOT NULL DEFAULT now(),
    UNIQUE (user_id, task_date)
);
CREATE INDEX IF NOT EXISTS daily_tasks_date_idx ON daily_tasks (task_date, user_id);
