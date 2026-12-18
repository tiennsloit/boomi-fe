// Single-file bundle for the Boomi platform's custom UI (npm run build:boomi):
// build/index.js. The platform supplies the markup and the messaging library.

import { join } from "node:path";
import { bundleUi, envFile, here } from "./ui-bundle.mjs";

const count = await bundleUi(join(here, "build", "index.js"));
console.log(`build/index.js built with ${count} VITE_* value(s) from ${envFile}`);
