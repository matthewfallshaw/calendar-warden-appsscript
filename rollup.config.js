import { babel } from "@rollup/plugin-babel";
import commonjs from "@rollup/plugin-commonjs";
import { nodeResolve } from "@rollup/plugin-node-resolve";
import copy from "rollup-plugin-copy";

const extensions = [".ts", ".js"];

const preventTreeShakingPlugin = () => {
  return {
    name: "no-treeshaking",
    resolveId(id, importer) {
      if (!importer) {
        // let's not treeshake entry points, as we're not exporting anything in App Scripts
        return { id, moduleSideEffects: "no-treeshake" };
      }
      return null;
    },
  };
};

// Third-party code's warnings are not ours to fix; our own still surface.
const onwarn = (warning, warn) => {
  const fromDependency =
    warning.id?.includes("/node_modules/") ||
    warning.ids?.every((id) => id.includes("/node_modules/"));
  if (fromDependency) return;
  warn(warning);
};

export default {
  input: "./src/index.ts",
  onwarn,
  output: {
    file: "build/index.js",
    format: "cjs",
  },
  plugins: [
    preventTreeShakingPlugin(),
    nodeResolve({ extensions }),
    commonjs(),
    // Dependencies are transpiled too: Apps Script's V8 rejects class fields
    // (https://developers.google.com/apps-script/guides/v8-runtime), which zod uses.
    babel({
      extensions,
      babelHelpers: "bundled",
      babelrc: false,
      configFile: false,
      presets: [
        ["@babel/preset-env", { targets: "chrome 70", bugfixes: true }],
        "@babel/preset-typescript",
      ],
    }),
    copy({
      targets: [
        { src: "appsscript.json", dest: "build" },
        { src: "*.html", dest: "build" },
      ],
    }),
  ],
};
