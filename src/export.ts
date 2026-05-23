import fs from 'fs';
import path from 'path';
import { connectDB, disconnectDB } from './db';
import { BrandModel } from './schema/brand.schema';

async function main(): Promise<void> {
  await connectDB();

  const allBrands = await BrandModel.find({}).lean();

  const outputPath = path.join(process.cwd(), 'brands-exported.json');
  fs.writeFileSync(outputPath, JSON.stringify(allBrands, null, 2));

  await disconnectDB();
}

main().catch((err) => {
  console.error('Fatal error:', err);
  process.exit(1);
});
