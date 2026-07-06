import dotenv from 'dotenv';
import mongoose from 'mongoose';
import bcrypt from 'bcryptjs';
import XLSX from 'xlsx';
import path from 'path';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
dotenv.config({ path: path.join(__dirname, '.env') });

const EXCEL_FILE = path.join(__dirname, 'Employee_details.xlsx');
const MONGODB_URI = process.env.MONGODB_URI;
const MONGODB_DB = process.env.MONGODB_DB || 'ems_db';
const DEFAULT_PASSWORD = process.env.DEFAULT_PASSWORD || '';

const userSchema = new mongoose.Schema(
  {
    username: { type: String, required: true },
    userid: { type: String, required: true, unique: true },
    email: { type: String, required: true, unique: true },
    designation: { type: String },
    department: { type: String },
    reporting_manager: { type: String },
    reporting_manager_id: { type: String },
    gender: { type: String },
    hod_name: { type: String },
    hod_id: { type: String },
    company: { type: String },
    domestic_level: { type: String },
    international_level: { type: String },
    role: { type: String, default: 'employee' },
    phone: { type: String },
    phone_verified: { type: Boolean, default: false },
    encrypted_password: { type: String },
  },
  {
    timestamps: { createdAt: 'created_at', updatedAt: 'updated_at' },
    strict: false,
  }
);

const User = mongoose.models.User || mongoose.model('User', userSchema);

const normalizeEmployeeId = (value) => String(value ?? '').trim().toUpperCase();

const normalizePhone = (phone) => {
  if (phone === null || phone === undefined || String(phone).trim() === '') {
    return undefined;
  }

  let cleaned = String(phone).replace(/[\s-]/g, '');
  if (!cleaned.startsWith('+')) {
    cleaned = '+91' + cleaned.replace(/^0+/, '');
  }
  return cleaned;
};

const normalizeGender = (value) => {
  const gender = String(value ?? '').trim().toUpperCase();
  if (gender === 'M' || gender === 'MALE') return 'Male';
  if (gender === 'F' || gender === 'FEMALE') return 'Female';
  return String(value ?? '').trim();
};

const cleanText = (value) => {
  if (value === null || value === undefined) return undefined;
  const text = String(value).trim();
  return text === '' ? undefined : text;
};

const readEmployeesFromExcel = () => {
  const workbook = XLSX.readFile(EXCEL_FILE);
  const sheetName = workbook.SheetNames[0];
  const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: '' });

  return rows
    .map((row) => ({
      company: cleanText(row.company),
      userid: normalizeEmployeeId(row.userid),
      username: cleanText(row.username),
      email: cleanText(row.email)?.toLowerCase(),
      gender: normalizeGender(row.gender),
      reporting_manager_id: normalizeEmployeeId(row.reporting_manager_id),
      reporting_manager: cleanText(row.reporting_manager),
      hod_id: normalizeEmployeeId(row.hod_id),
      hod_name: cleanText(row.hod_name),
      designation: cleanText(row.designation),
      department: cleanText(row.department),
      domestic_level: cleanText(row.domestic_level),
      international_level: cleanText(row.international_level),
      phone: normalizePhone(row.phone),
    }))
    .filter((row) => row.userid && row.username && row.email);
};

const buildUserDocument = async (row, defaultPasswordHash) => {
  const now = new Date();
  const document = {
    username: row.username,
    userid: row.userid,
    email: row.email,
    designation: row.designation,
    department: row.department,
    reporting_manager: row.reporting_manager,
    reporting_manager_id: row.reporting_manager_id,
    gender: row.gender,
    hod_name: row.hod_name,
    hod_id: row.hod_id,
    company: row.company,
    domestic_level: row.domestic_level,
    international_level: row.international_level,
    role: 'employee',
    phone_verified: false,
    updated_at: now,
  };

  if (row.phone) {
    document.phone = row.phone;
  }

  if (defaultPasswordHash) {
    document.encrypted_password = defaultPasswordHash;
  }

  return document;
};

const importEmployees = async () => {
  if (!MONGODB_URI) {
    throw new Error('MONGODB_URI is missing from .env');
  }

  const employees = readEmployeesFromExcel();
  if (employees.length === 0) {
    throw new Error('No valid employee rows found in Employee_details.xlsx');
  }

  console.log(`Read ${employees.length} employee rows from Excel`);

  await mongoose.connect(MONGODB_URI, { dbName: MONGODB_DB });
  console.log(`Connected to MongoDB database: ${MONGODB_DB}`);

  const defaultPasswordHash = DEFAULT_PASSWORD
    ? await bcrypt.hash(DEFAULT_PASSWORD, 10)
    : null;

  const operations = [];
  for (const employee of employees) {
    const document = await buildUserDocument(employee, defaultPasswordHash);

    operations.push({
      updateOne: {
        filter: { userid: employee.userid },
        update: {
          $set: document,
          $setOnInsert: { created_at: new Date() },
        },
        upsert: true,
      },
    });
  }

  const result = await User.bulkWrite(operations, { ordered: false });

  console.log('Import complete');
  console.log(`Inserted: ${result.upsertedCount}`);
  console.log(`Updated: ${result.modifiedCount}`);
  console.log(`Matched: ${result.matchedCount}`);
};

importEmployees()
  .catch((error) => {
    console.error('Import failed:', error.message);
    if (error.writeErrors?.length) {
      console.error('Write errors:', error.writeErrors.slice(0, 5));
    }
    process.exitCode = 1;
  })
  .finally(async () => {
    await mongoose.disconnect();
  });
