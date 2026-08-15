-- Run this script in MySQL Workbench before starting the app.
-- It creates the project database and student_profiles table.

CREATE DATABASE IF NOT EXISTS ai_career_db
  CHARACTER SET utf8mb4
  COLLATE utf8mb4_unicode_ci;

USE ai_career_db;

CREATE TABLE IF NOT EXISTS student_profiles (
    id INT AUTO_INCREMENT PRIMARY KEY,
    email VARCHAR(255) NOT NULL,
    full_name VARCHAR(255) NOT NULL,
    phone VARCHAR(50),
    gender VARCHAR(50),
    branch VARCHAR(255),
    grad_year INT,
    ssc_percentage FLOAT,
    hsc_percentage FLOAT,
    degree_percentage FLOAT,
    mba_percentage FLOAT,
    aptitude_percentage FLOAT,
    work_experience VARCHAR(20),
    target_role VARCHAR(120),
    communication_level VARCHAR(50),
    skills_json JSON,
    certifications_json JSON,
    projects_json JSON,
    profile_json LONGTEXT,
    avatar_data_url LONGTEXT,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
    UNIQUE KEY uk_student_email (email)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
