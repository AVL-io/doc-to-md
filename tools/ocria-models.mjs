// OCRia-nano 1.5 model files (Latin script only) used by the optional OCRia-nano OCR engine.
// The files are fetched once from the model's official Hugging Face release, checked against
// pinned SHA-256 hashes (the same pins as @llamaindex/liteparse-wasm 2.23.3), and kept in
// .cache/ so later builds work offline. Set OCRIA_DIR to use a folder that already holds them.
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';

export const OCRIA_VERSION = '1.5.0';
const BASE = `https://huggingface.co/llamaindex/OCRia-nano/resolve/v${OCRIA_VERSION}/`;

export const OCRIA_FILES = {
  'det.onnx': '1b02389ed66947eedf208dbf8547491d8c03a929b4e17b9529a9b601a21f7f83',
  'det.meta.json': 'ada6b3c5de0800eb43fa81dbec714d47cd2a712a22952ef23cf38c805b27350e',
  'router.onnx': 'daccb2e3ce3891b7cb95037ada3861e05fd288d7678d2a1e662d9483e04dd361',
  'rec_latin.onnx': '5e97fcd6a2ce80dc0dbf7f5765d1536344dd6f89bb83444861b6d9432940db10',
  'rec_latin.charset.json': '28750343723775058ac5f5455bca5d23bd31a9f93d887ae70260e3ac029988d0',
  'rec_latin.meta.json': '955ab1af09fed77c7da9449693e4a1aab79ca50c9fb258a4c431e9acec0e21dd',
  'LICENSE': null, // model licence: shipped with the files, not pinned
};

const sha256 = (buf) => crypto.createHash('sha256').update(buf).digest('hex');

/** Returns the folder that holds verified copies of every model file. */
export async function ensureOcriaModels(root) {
  const dir = process.env.OCRIA_DIR ? path.resolve(process.env.OCRIA_DIR) : path.join(root, '.cache', `ocria-nano-${OCRIA_VERSION}`);
  fs.mkdirSync(dir, { recursive: true });
  for (const [name, pin] of Object.entries(OCRIA_FILES)) {
    const file = path.join(dir, name);
    if (fs.existsSync(file) && (!pin || sha256(fs.readFileSync(file)) === pin)) continue;
    let buf;
    try {
      const res = await fetch(BASE + name);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      buf = Buffer.from(await res.arrayBuffer());
    } catch (e) {
      throw new Error(`Could not download the OCRia-nano model file ${name} from Hugging Face (${e.message}). ` +
        'Connect to the internet once, or set OCRIA_DIR to a folder that already holds the files.');
    }
    if (pin && sha256(buf) !== pin) throw new Error(`OCRia-nano model file ${name} does not match its pinned SHA-256 hash.`);
    fs.writeFileSync(file, buf);
  }
  return dir;
}
