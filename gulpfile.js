'use strict';
const gulp = require('gulp');
const build = require('@microsoft/sp-build-web');
const webpack = require('webpack');
const fs = require('fs');  
const path = require('path');
const bundleAnalyzer = require('webpack-bundle-analyzer');

var getTasks = build.rig.getTasks;
build.rig.getTasks = function () {
    var result = getTasks.call(build.rig);
    result.set('serve', result.get('serve-deprecated'));
    return result;
};

var isProduction = false;
if (process.argv.indexOf('--production') > -1 || process.argv.indexOf('--ship') > -1) {
    isProduction = true;
}

var isFast = false;
if (process.argv.indexOf('--fast') > -1) {
    isFast = true;
}

if (isProduction) {
    console.log("Webpack: Building production code");
     let packageSolution = JSON.parse(fs.readFileSync("./config/custom.json", 'utf8'));
     console.log(packageSolution.InstrumentKey);
    build.configureWebpack.mergeConfig({
        additionalConfiguration: (generatedConfiguration) => {
             //Application Insight Instrument key
             let plugin, pluginDefine;
             for (var i = 0; i < generatedConfiguration.plugins.length; i++) {
               plugin = generatedConfiguration.plugins[i];
               if (plugin instanceof webpack.DefinePlugin) {
                 pluginDefine = plugin;
               }
             }
             const targetval = generatedConfiguration.args['AZURE_APPINSIGHTS_INSTRUMENTATIONKEY_ENVV'];  
             let envVarKey = process.env.SiteUrl;
            let envInstruKey = '${env:AZURE_APPINSIGHTS_INSTRUMENTATIONKEY_ENVV}';

         console.log('Pipeline fetching Intstru key New :',+targetval);
         console.log('Pipeline fetching Site URL key :',+envVarKey);
         console.log('Pipeline fetching Instrument key :',+process.env.AZURE_APPINSIGHTS_INSTRUMENTATIONKEY_ENVV);
            pluginDefine.definitions.AZURE_APPINSIGHTS_INSTRUMENTATIONKEY_ENVV = JSON.stringify(
                process.env.AZURE_APPINSIGHTS_INSTRUMENTATIONKEY_ENVV
            );

            const lastDirName = path.basename(__dirname);
            const dropPath = path.join(__dirname, 'temp', 'stats');
            generatedConfiguration.plugins.push(
                new webpack.DefinePlugin({ 'process.env': { 'NODE_ENV': JSON.stringify('production') } })
            );
            generatedConfiguration.plugins.push(
                new webpack.BannerPlugin({ banner: "Athena WebParts" })
            );
            if (false === isFast) {
                generatedConfiguration.plugins.push(new bundleAnalyzer.BundleAnalyzerPlugin({
                    openAnalyzer: false,
                    analyzerMode: 'static',
                    reportFilename: path.join(dropPath, `${lastDirName}.stats.html`),
                    generateStatsFile: true,
                    statsFilename: path.join(dropPath, `${lastDirName}.stats.json`),
                    logLevel: 'error'
                }));
            }
            return generatedConfiguration;
        }
    });
}
else {
    console.log("Webpack: Building development code");
    
   
    if (false === isFast) {
        build.configureWebpack.mergeConfig({
            additionalConfiguration: (generatedConfiguration) => {
                //Application Insight Instrument key
                let plugin, pluginDefine;
                for (var i = 0; i < generatedConfiguration.plugins.length; i++) {
                  plugin = generatedConfiguration.plugins[i];
                  if (plugin instanceof webpack.DefinePlugin) {
                    pluginDefine = plugin;
                  }
                }
            
                  pluginDefine.definitions.AZURE_APPINSIGHTS_INSTRUMENTATIONKEY_ENVV = JSON.stringify(
                    "8b5ac6d9-20d1-46e3-a581-fec04db35bc9"
                  );
                 

                const lastDirName = path.basename(__dirname);
                const dropPath = path.join(__dirname, 'temp', 'stats');
                generatedConfiguration.plugins.push(new bundleAnalyzer.BundleAnalyzerPlugin({
                    openAnalyzer: false,
                    analyzerMode: 'static',
                    reportFilename: path.join(dropPath, `${lastDirName}.stats.html`),
                    generateStatsFile: true,
                    statsFilename: path.join(dropPath, `${lastDirName}.stats.json`),
                    logLevel: 'error'
                }));
                generatedConfiguration.plugins.push(
                    new webpack.BannerPlugin({ banner: "Athena WebParts" })
                );
                return generatedConfiguration;
            }
        });
    }
}
// build
build.addSuppression(`Warning - [sass] The local CSS class 'ms-Grid' is not camelCase and will not be type-safe.`);
build.initialize(gulp);