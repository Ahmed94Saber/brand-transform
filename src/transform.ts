import { connectDB, disconnectDB } from './db';
import { BrandModel } from './schema/brand.schema';

const MIN_YEAR = 1600;
const MAX_YEAR = new Date().getFullYear();
const MIN_LOCATIONS = 1;


function extractYear(value: unknown): number | null {
  if (typeof value === 'number' && Number.isFinite(value)) {
    const n = Math.floor(value);
    if (n >= MIN_YEAR && n <= MAX_YEAR) return n;
  }
  if (typeof value === 'string') {
    const n = parseInt(value, 10);
    if (!isNaN(n) && n >= MIN_YEAR && n <= MAX_YEAR) return n;
  }
  return null;
}

function extractLocations(value: unknown): number | null {
  if (typeof value === 'number' && Number.isFinite(value)) {
    const n = Math.floor(value);
    if (n >= MIN_LOCATIONS) return n;
  }
  if (typeof value === 'string') {
    const n = parseInt(value, 10);
    if (!isNaN(n) && n >= MIN_LOCATIONS) return n;
  }
  return null;
}

function extractString(value: unknown): string | null {
  if (typeof value === 'string' && value.trim().length > 0) return value.trim();
  return null;
}


async function main(): Promise<void> {
  await connectDB();

  const docs = await BrandModel.collection.find({}).toArray();

  for (const doc of docs) {
    const id = doc._id;
    const $set: Record<string, unknown> = {};
    const $unset: Record<string, ''> = {};

    
    const brandObj = doc['brand'] as Record<string, unknown> | string | undefined;
    const brandName =
      extractString(doc['brandName']) ??
      extractString(typeof brandObj === 'object' && brandObj !== null ? brandObj['name'] : null);

    if (brandName) $set['brandName'] = brandName;

    
    const yearFounded =
      extractYear(doc['yearFounded']) ??
      extractYear(doc['yearCreated']) ??
      extractYear(doc['yearsFounded']) ??
      MIN_YEAR;

    $set['yearFounded'] = yearFounded;

    if ('yearCreated' in doc) $unset['yearCreated'] = '';
    if ('yearsFounded' in doc) $unset['yearsFounded'] = '';

    
    const headquarters =
      extractString(doc['headquarters']) ??
      extractString(doc['hqAddress']);

    if (headquarters) $set['headquarters'] = headquarters;

    if ('hqAddress' in doc) $unset['hqAddress'] = '';


    $set['numberOfLocations'] = extractLocations(doc['numberOfLocations']) ?? MIN_LOCATIONS;

    
    if ('brand' in doc) $unset['brand'] = '';

    const updateOp: Record<string, unknown> = { $set };
    if (Object.keys($unset).length > 0) updateOp['$unset'] = $unset;

    try {
      const instance = new BrandModel({
        _id: id,
        brandName: $set['brandName'],
        yearFounded: $set['yearFounded'],
        headquarters: $set['headquarters'],
        numberOfLocations: $set['numberOfLocations'],
      });
      await instance.validate();

      await BrandModel.updateOne({ _id: id }, updateOp);
    } catch (err) {
      console.error(`✗ [${id}] Validation/update failed:`, (err as Error).message);
    }
  }

  await disconnectDB();
}

main().catch((err) => {
  console.error('Fatal error:', err);
  process.exit(1);
});
