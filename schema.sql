-- Sample database for the attendance register. The names are made up.
CREATE DATABASE IF NOT EXISTS d85;
USE d85;

CREATE TABLE IF NOT EXISTS attendance2 (
    roll_no INT PRIMARY KEY,
    uid     VARCHAR(20) NOT NULL,
    name    VARCHAR(100) NOT NULL
);

INSERT INTO attendance2 (roll_no, uid, name) VALUES
    (1, 'S001', 'ASHA KUMAR'),
    (2, 'S002', 'RAVI SHANKAR'),
    (3, 'S003', 'MEERA NAIR');
