const fs = require("fs");
const path = require("path");
const { Pool } = require("pg");
const dotenv = require("dotenv");

const rootDir = path.join(__dirname, "..");
dotenv.config({ path: path.join(rootDir, ".env") });

const sourceUrl = process.env.SOURCE_DATABASE_URL;
const targetUrl = process.argv[2] || process.env.TARGET_DATABASE_URL;

const productColumns = [
  "name",
  "sku",
  "description",
  "category",
  "subcategory",
  "supplier",
  "min_stock",
  "cost",
  "price",
  "location"
];

function isLocalUrl(value) {
  return /localhost|127\.0\.0\.1|::1/i.test(String(value || ""));
}

function connectionLabel(value) {
  try {
    const url = new URL(value);
    const database = url.pathname.replace(/^\//, "") || "sin_base";
    return `${url.hostname}/${database}`;
  } catch (_error) {
    return "conexion";
  }
}

function assertConnectionUrls() {
  if (!sourceUrl) {
    throw new Error("Falta SOURCE_DATABASE_URL con la base origen de Tepeapulco.");
  }

  if (!targetUrl) {
    throw new Error("Falta TARGET_DATABASE_URL o pasa la URL destino como argumento.");
  }

  if (sourceUrl === targetUrl) {
    throw new Error("La URL origen y la URL destino son iguales. No se puede copiar sobre la misma base.");
  }
}

function poolFor(connectionString) {
  return new Pool({
    connectionString,
    ssl: isLocalUrl(connectionString) ? undefined : { rejectUnauthorized: false }
  });
}

async function ensureTargetSchema(client) {
  const schemaSql = fs.readFileSync(path.join(rootDir, "schema.sql"), "utf8");
  await client.query(schemaSql);

  await client.query(`ALTER TABLE products ADD COLUMN IF NOT EXISTS description TEXT NOT NULL DEFAULT ''`);
  await client.query(`ALTER TABLE products ADD COLUMN IF NOT EXISTS subcategory TEXT NOT NULL DEFAULT ''`);
  await client.query(`ALTER TABLE products ADD COLUMN IF NOT EXISTS supplier TEXT NOT NULL DEFAULT ''`);
  await client.query(`ALTER TABLE products ADD COLUMN IF NOT EXISTS location TEXT NOT NULL DEFAULT ''`);
}

async function tableExists(client, table) {
  const result = await client.query(`SELECT to_regclass($1) AS name`, [`public.${table}`]);
  return Boolean(result.rows[0]?.name);
}

async function existingColumns(client, table) {
  const result = await client.query(
    `SELECT column_name
     FROM information_schema.columns
     WHERE table_schema = 'public'
       AND table_name = $1`,
    [table]
  );
  return new Set(result.rows.map((row) => row.column_name));
}

async function readSourceProducts(client) {
  if (!(await tableExists(client, "products"))) {
    throw new Error("La base origen no tiene tabla products.");
  }

  const availableColumns = await existingColumns(client, "products");
  const selectedColumns = productColumns.filter((column) => availableColumns.has(column));
  const result = await client.query(`SELECT ${selectedColumns.join(", ")} FROM products ORDER BY name ASC, sku ASC`);

  return result.rows.map((row) => ({
    name: String(row.name || "").trim(),
    sku: String(row.sku || "").trim().toUpperCase(),
    description: String(row.description || "").trim(),
    category: String(row.category || "").trim(),
    subcategory: String(row.subcategory || "").trim(),
    supplier: String(row.supplier || "").trim(),
    min_stock: Number.isInteger(Number(row.min_stock)) ? Number(row.min_stock) : 0,
    cost: Number.isFinite(Number(row.cost)) ? Number(row.cost) : 0,
    price: Number.isFinite(Number(row.price)) ? Number(row.price) : 0,
    location: String(row.location || "").trim()
  })).filter((product) => product.name && product.sku && product.category);
}

async function insertTargetProducts(client, products) {
  for (const product of products) {
    await client.query(
      `INSERT INTO products
       (name, sku, description, category, subcategory, supplier, stock, min_stock, cost, price, location)
       VALUES ($1, $2, $3, $4, $5, $6, 0, $7, $8, $9, $10)`,
      [
        product.name,
        product.sku,
        product.description,
        product.category,
        product.subcategory,
        product.supplier,
        product.min_stock,
        product.cost,
        product.price,
        product.location
      ]
    );
  }
}

async function main() {
  assertConnectionUrls();

  const source = poolFor(sourceUrl);
  const target = poolFor(targetUrl);
  const sourceClient = await source.connect();
  const targetClient = await target.connect();

  try {
    console.log(`Origen: ${connectionLabel(sourceUrl)}`);
    console.log(`Destino: ${connectionLabel(targetUrl)}`);
    console.log("Leyendo catalogo de productos...");

    const products = await readSourceProducts(sourceClient);
    if (!products.length) {
      throw new Error("No encontre productos validos en la base origen. No se modifico el destino.");
    }

    console.log(`Productos encontrados: ${products.length}`);
    console.log("Preparando destino y dejando stock en 0...");

    await targetClient.query("BEGIN");
    await ensureTargetSchema(targetClient);
    await targetClient.query(`
      TRUNCATE TABLE
        stock_alerts,
        purchase_entries,
        movements,
        products
      RESTART IDENTITY CASCADE
    `);
    await insertTargetProducts(targetClient, products);
    await targetClient.query("COMMIT");

    console.log(`Listo. Se copiaron ${products.length} productos con stock 0.`);
  } catch (error) {
    await targetClient.query("ROLLBACK").catch(() => {});
    throw error;
  } finally {
    sourceClient.release();
    targetClient.release();
    await source.end();
    await target.end();
  }
}

main().catch((error) => {
  console.error(`No se pudo copiar el catalogo: ${error.message}`);
  process.exit(1);
});
