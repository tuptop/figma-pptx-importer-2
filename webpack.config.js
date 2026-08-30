const HtmlWebpackPlugin = require("html-webpack-plugin");
const HtmlInlineScriptPlugin = require("html-inline-script-webpack-plugin");
const path = require("path");

module.exports = (env, argv) => {
  const isProduction = argv.mode === "production";

  return {
    entry: {
      code: "./src/code.ts",
      ui: "./src/ui.ts",
    },
    resolve: {
      extensions: [".ts", ".js"],
    },
    target: "web", // для Figma плагинов обычно web
    module: {
      rules: [
        { test: /\.ts$/, use: "ts-loader", exclude: /node_modules/ },
        { test: /\.css$/, use: ["style-loader", "css-loader"] },
      ],
    },
    output: {
      filename: "[name].js", // создаст code.js и ui.js
      path: path.resolve(__dirname, "dist"),
      // не указываем library, чтобы не было module.exports
    },
    optimization: {
      runtimeChunk: false,
      minimize: isProduction,
    },
    plugins: [
      new HtmlWebpackPlugin({
        template: "./src/ui.html",
        filename: "ui.html",
        chunks: ["ui"],
        inject: "body",
        scriptLoading: "blocking",
      }),
      new HtmlInlineScriptPlugin({
        scriptMatchPattern: [/ui\.js$/],
      }),
    ],
    devtool: isProduction ? false : "inline-source-map",
  };
};