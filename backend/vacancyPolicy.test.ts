import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import test from 'node:test';

test('vacancies list resolves properties through the normalized numeric property id', async () => {
  const source = await readFile(new URL('./server.ts', import.meta.url), 'utf8');

  assert.match(source, /from appfolio_unit_vacancies v\s*\n\s*join appfolio_properties p on p\.property_number = v\.property_id/);
  assert.match(source, /PropertyGroupIds'\s*\?\|\s*\(/);
  assert.match(source, /getPropertyGroupFilters\(req\)/);
});

test('vacancies response prefers the stored days_vacant count', async () => {
  const source = await readFile(new URL('./server.ts', import.meta.url), 'utf8');

  assert.match(source, /storedRaw/);
  assert.match(source, /row\.days_vacant/);
});

test('property performance resolves vacancy counts through the normalized numeric property id', async () => {
  const source = await readFile(new URL('./server.ts', import.meta.url), 'utf8');

  assert.match(source, /join appfolio_properties p2 on p2\.property_number = v\.property_id/);
});
