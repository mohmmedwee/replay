const path = require('path');
const HtmlWebpackPlugin = require('html-webpack-plugin');
const CopyWebpackPlugin = require('copy-webpack-plugin');

module.exports = (env, argv) => {
  const isProduction = argv.mode === 'production';
  
  return {
    entry: {
      personalTab: './src/tabs/personalTab/index.js',
      bot: './src/bot/bot.js'
    },
    output: {
      path: path.resolve(__dirname, 'dist'),
      filename: '[name].js',
      clean: true
    },
    module: {
      rules: [
        {
          test: /\.js$/,
          exclude: /node_modules/,
          use: {
            loader: 'babel-loader',
            options: {
              presets: ['@babel/preset-env', '@babel/preset-react']
            }
          }
        },
        {
          test: /\.css$/,
          use: ['style-loader', 'css-loader']
        }
      ]
    },
    plugins: [
      new HtmlWebpackPlugin({
        template: './src/tabs/personalTab/index.html',
        filename: 'tabs/personalTab/index.html',
        chunks: ['personalTab']
      }),
      new CopyWebpackPlugin({
        patterns: [
          {
            from: 'src/tabs/personalTab/styles.css',
            to: 'tabs/personalTab/styles.css'
          },
          {
            from: 'src/manifest/manifest.json',
            to: 'manifest/manifest.json'
          }
        ]
      })
    ],
    devServer: {
      static: {
        directory: path.join(__dirname, 'dist')
      },
      compress: true,
      port: 3000,
      https: true,
      hot: false,
      headers: {
        'Access-Control-Allow-Origin': '*'
      }
    },
    resolve: {
      extensions: ['.js', '.jsx', '.json']
    },
    devtool: isProduction ? 'source-map' : 'eval-source-map',
    externals: {
      '@microsoft/teams-js': 'microsoftTeams'
    }
  };
}; 