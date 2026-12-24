// Lint for the add-in's own scripts: catches names used without being defined, which the
// browser only reports when that line runs. node_modules/.bin/eslint . (or npm run lint)
const globals = require("globals");

module.exports = [
  { ignores: ["js/builder/**"] }, // built from react/src
  {
    files: ["js/**/*.js"],
    languageOptions: {
      ecmaVersion: 5,
      sourceType: "script",
      globals: Object.assign({}, globals.browser, globals.es2015, { Office: "readonly", PowerPoint: "readonly", OfficeExtension: "readonly", JSZip: "readonly" })
    },
    rules: {
      "no-undef": "error",
      "no-redeclare": "error",
      "no-dupe-keys": "error",
      "no-unreachable": "error"
    }
  }
];
