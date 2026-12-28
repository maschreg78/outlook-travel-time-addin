const path = require("path");
const devCerts = require("office-addin-dev-certs");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");

const urlDev = "https://localhost:3000/";
// Öffentliche Adresse auf GitHub Pages. Die CI setzt ADDIN_PUBLIC_URL automatisch aus dem Repository-Namen.
// Eigene IDs für die gehostete Version: Outlook speichert Manifeste je ID zwischen. Mit derselben ID
// wie die lokale Testversion lädt es sonst weiter die alten localhost-Adressen.
const PROD_IDS = {
  "910a7a91-194c-47be-92d2-5762087e768c": "e3d6a871-d2aa-4d3f-b9c2-f46edb37e8a7", // manifest.json
  "3ce3112b-9130-4918-812a-c35200eecd4f": "72f3c08c-285f-4351-9af9-42fda0411231", // manifest.xml
};
const urlProd = (process.env.ADDIN_PUBLIC_URL || "https://maschreg78.github.io/outlook-travel-time-addin/").replace(/\/?$/, "/");

async function getHttpsOptions() {
  const httpsOptions = await devCerts.getHttpsServerOptions();
  return { ca: httpsOptions.ca, key: httpsOptions.key, cert: httpsOptions.cert };
}

module.exports = async (env, options) => {
  const dev = options.mode === "development";
  return {
    devtool: dev ? "source-map" : false,
    entry: {
      taskpane: ["./src/taskpane/taskpane.ts", "./src/taskpane/taskpane.html"],
      events: "./src/events/events.ts",
    },
    output: {
      path: path.resolve(__dirname, "dist"),
      filename: "[name].js",
      clean: true,
    },
    // Das Events-Bundle läuft im klassischen Outlook in einer JavaScript-only-Runtime:
    // keine Code-Splitting-Chunks und kein Runtime-Chunk, alles in eine Datei.
    optimization: { splitChunks: false, runtimeChunk: false },
    // MSAL macht die Bundles ca. 300 KB groß; das ist für ein Add-in in Ordnung.
    performance: { maxAssetSize: 512_000, maxEntrypointSize: 512_000 },
    resolve: { extensions: [".ts", ".js"] },
    module: {
      rules: [
        { test: /\.ts$/, exclude: /node_modules/, use: "babel-loader" },
        {
          test: /\.html$/,
          exclude: /node_modules/,
          loader: "html-loader",
          // Die Websocket-Freigabe für das Live-Neuladen braucht nur der lokale Dev-Server.
          options: { preprocessor: (content) => (dev ? content : content.replace(" wss://localhost:3000", "")) },
        },
      ],
    },
    plugins: [
      new HtmlWebpackPlugin({
        filename: "taskpane.html",
        template: "./src/taskpane/taskpane.html",
        chunks: ["taskpane"],
      }),
      // Leere Rücksprungseite für das MSAL-Popup (nur im Ausweichfall ohne NAA).
      new HtmlWebpackPlugin({
        filename: "redirect.html",
        template: "./src/taskpane/redirect.html",
        chunks: [],
      }),
      new HtmlWebpackPlugin({
        filename: "events.html",
        template: "./src/events/events.html",
        chunks: ["events"],
      }),
      new CopyWebpackPlugin({
        patterns: [
          { from: "assets/*", to: "assets/[name][ext]" },
          // Startseite für die SupportUrl im Manifest.
          { from: "src/index.html", to: "index.html" },
          {
            from: "manifest.{json,xml}",
            to: "[name][ext]",
            transform(content) {
              if (dev) return content;
              // In Produktion liegt events.js direkt im Wurzelverzeichnis, nicht unter /public.
              let text = content
                .toString()
                .replace(new RegExp(`${urlDev}public/`, "g"), urlProd)
                .replace(new RegExp(urlDev, "g"), urlProd);
              for (const [devId, prodId] of Object.entries(PROD_IDS)) text = text.replaceAll(devId, prodId);
              return text;
            },
          },
        ],
      }),
    ],
    devServer: {
      static: { directory: path.join(__dirname, "dist"), publicPath: "/public" },
      headers: { "Access-Control-Allow-Origin": "*" },
      server: {
        type: "https",
        options: env.WEBPACK_BUILD || options.https !== undefined ? options.https : await getHttpsOptions(),
      },
      port: process.env.npm_package_config_dev_server_port || 3000,
    },
  };
};
