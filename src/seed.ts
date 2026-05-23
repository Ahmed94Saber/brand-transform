import { faker } from '@faker-js/faker';
import ExcelJS from 'exceljs';
import path from 'path';
import { connectDB, disconnectDB } from './db';
import { BrandModel } from './schema/brand.schema';

const CURRENT_YEAR = new Date().getFullYear();
const MIN_YEAR = 1600;

interface SeedCase {
  caseName: string;
  description: string;
  keyFieldValues: string;
  expectedOutcome: string;
  data: {
    brandName: string;
    yearFounded: number;
    headquarters: string;
    numberOfLocations: number;
  };
}


const seedCases: SeedCase[] = [
  {
    caseName: 'Typical valid brand',
    description: 'All fields valid with realistic average values',
    keyFieldValues: 'yearFounded: ~1990, numberOfLocations: ~500',
    expectedOutcome: 'Pass',
    data: {
      brandName: faker.company.name(),
      yearFounded: faker.number.int({ min: 1980, max: 2010 }),
      headquarters: faker.location.city(),
      numberOfLocations: faker.number.int({ min: 100, max: 999 }),
    },
  },
  {
    caseName: 'Minimum yearFounded',
    description: 'yearFounded set to schema minimum (1600) — boundary test',
    keyFieldValues: 'yearFounded: 1600',
    expectedOutcome: 'Pass',
    data: {
      brandName: faker.company.name(),
      yearFounded: MIN_YEAR,
      headquarters: faker.location.city(),
      numberOfLocations: faker.number.int({ min: 10, max: 500 }),
    },
  },
  {
    caseName: 'Maximum yearFounded (current year)',
    description: 'yearFounded set to the current year — brand founded this year',
    keyFieldValues: `yearFounded: ${CURRENT_YEAR}`,
    expectedOutcome: 'Pass',
    data: {
      brandName: faker.company.name(),
      yearFounded: CURRENT_YEAR,
      headquarters: faker.location.city(),
      numberOfLocations: faker.number.int({ min: 1, max: 10 }),
    },
  },
  {
    caseName: 'Minimum numberOfLocations',
    description: 'numberOfLocations = 1 — schema minimum, single-location brand',
    keyFieldValues: 'numberOfLocations: 1',
    expectedOutcome: 'Pass',
    data: {
      brandName: faker.company.name(),
      yearFounded: faker.number.int({ min: MIN_YEAR, max: CURRENT_YEAR }),
      headquarters: faker.location.city(),
      numberOfLocations: 1,
    },
  },
  {
    caseName: 'Maximum numberOfLocations',
    description: 'numberOfLocations very large — global franchise stress test',
    keyFieldValues: 'numberOfLocations: 50000',
    expectedOutcome: 'Pass',
    data: {
      brandName: faker.company.name(),
      yearFounded: faker.number.int({ min: 1900, max: 1980 }),
      headquarters: faker.location.city(),
      numberOfLocations: 50000,
    },
  },
  {
    caseName: 'Very long brandName',
    description: 'brandName is 80+ characters — boundary test for string length',
    keyFieldValues: 'brandName length: 80+ chars',
    expectedOutcome: 'Pass',
    data: {
      brandName: 'The International Corporation of Advanced Global Restaurant and Food Service Management Solutions',
      yearFounded: faker.number.int({ min: MIN_YEAR, max: CURRENT_YEAR }),
      headquarters: faker.location.city(),
      numberOfLocations: faker.number.int({ min: 1, max: 100 }),
    },
  },
  {
    caseName: 'brandName with special characters',
    description: 'brandName contains ampersand, comma, apostrophe — common in real brand names',
    keyFieldValues: "brandName: \"O'Brien, Ward & Associates\"",
    expectedOutcome: 'Pass',
    data: {
      brandName: "O'Brien, Ward & Associates",
      yearFounded: faker.number.int({ min: 1900, max: CURRENT_YEAR }),
      headquarters: faker.location.city(),
      numberOfLocations: faker.number.int({ min: 1, max: 500 }),
    },
  },
  {
    caseName: 'headquarters with special characters',
    description: 'headquarters city name contains accented/unicode characters',
    keyFieldValues: 'headquarters: "São Paulo"',
    expectedOutcome: 'Pass',
    data: {
      brandName: faker.company.name(),
      yearFounded: faker.number.int({ min: MIN_YEAR, max: CURRENT_YEAR }),
      headquarters: 'São Paulo',
      numberOfLocations: faker.number.int({ min: 1, max: 200 }),
    },
  },
  {
    caseName: 'Ancient brand (early valid year)',
    description: 'yearFounded in the 1600s — very old brand, still above schema minimum',
    keyFieldValues: 'yearFounded: 1642',
    expectedOutcome: 'Pass',
    data: {
      brandName: faker.company.name(),
      yearFounded: 1642,
      headquarters: faker.location.city(),
      numberOfLocations: faker.number.int({ min: 1, max: 50 }),
    },
  },
  {
    caseName: 'All boundary values combined',
    description: 'yearFounded at minimum AND numberOfLocations at minimum simultaneously',
    keyFieldValues: 'yearFounded: 1600, numberOfLocations: 1',
    expectedOutcome: 'Pass',
    data: {
      brandName: faker.company.name(),
      yearFounded: MIN_YEAR,
      headquarters: faker.location.city(),
      numberOfLocations: 1,
    },
  },
];


async function generateExcel(): Promise<void> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Seed Cases');

  sheet.columns = [
    { header: '#', key: 'num', width: 5 },
    { header: 'Case Name', key: 'caseName', width: 35 },
    { header: 'Description', key: 'description', width: 55 },
    { header: 'Key Field Values', key: 'keyFieldValues', width: 35 },
    { header: 'Expected Validation Outcome', key: 'expectedOutcome', width: 30 },
  ];

  const headerRow = sheet.getRow(1);
  headerRow.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  headerRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2E75B6' } };
  headerRow.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  headerRow.height = 30;

  seedCases.forEach((c, i) => {
    const row = sheet.addRow({
      num: i + 1,
      caseName: c.caseName,
      description: c.description,
      keyFieldValues: c.keyFieldValues,
      expectedOutcome: c.expectedOutcome,
    });
    row.alignment = { vertical: 'middle', wrapText: true };
    row.height = 40;
    if (i % 2 === 0) {
      row.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F7FC' } };
    }
  });

  const outputPath = path.join(process.cwd(), 'seed-cases.xlsx');
  await workbook.xlsx.writeFile(outputPath);
}


async function main(): Promise<void> {
  await connectDB();

  const documents = seedCases.map((c) => c.data);
  const inserted = await BrandModel.insertMany(documents);
  inserted.forEach((doc, i) => {
  });

  await generateExcel();

  await disconnectDB();
}

main().catch((err) => {
  console.error('Fatal error:', err);
  process.exit(1);
});
