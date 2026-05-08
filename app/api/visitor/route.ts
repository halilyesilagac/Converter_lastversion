import { NextResponse } from 'next/server';
import { readFile, writeFile, mkdir } from 'fs/promises';
import path from 'path';

const DATA_DIR = path.join(process.cwd(), 'data');
const VISITOR_FILE = path.join(DATA_DIR, 'visitors.json');

async function ensureDataDir() {
  try {
    await mkdir(DATA_DIR, { recursive: true });
  } catch (e) {
    // ignore
  }
}

async function readCount(): Promise<number> {
  try {
    const raw = await readFile(VISITOR_FILE, 'utf-8');
    const j = JSON.parse(raw);
    return Number(j.count || 0);
  } catch (e) {
    return 0;
  }
}

async function writeCount(n: number) {
  await ensureDataDir();
  await writeFile(VISITOR_FILE, JSON.stringify({ count: n }, null, 2), 'utf-8');
}

export async function GET() {
  const count = await readCount();
  return NextResponse.json({ count });
}

export async function POST() {
  const current = await readCount();
  const next = current + 1;
  try {
    await writeCount(next);
  } catch (e) {
    // ignore write errors but still return incremented value
  }
  return NextResponse.json({ count: next });
}
