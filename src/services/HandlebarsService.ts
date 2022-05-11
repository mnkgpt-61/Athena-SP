import { ServiceScope, ServiceKey } from '@microsoft/sp-core-library';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { SPComponentLoader } from "@microsoft/sp-loader";
import HandlebarUtilities from '../framework/HandlebarUtilities';
import { Dictionary } from '../framework/Dictionary';

// import * as PromiseQueue from 'promise-queue';

const HANDLEBARSCDN: string = "https://cdnjs.cloudflare.com/ajax/libs/handlebars.js/4.0.11/handlebars.min.js";
export interface IHandlebarsService {
    transformTemplate(templateUrl: string, data: any): Promise<string>;
    transformString(template: string, data: any): Promise<string>;
    getTemplatesPath(templateUrl: string, folderName: string): ITemplatesPath;
    registerHelper(name: string, func: (args) => any);
    loadHandlebars(): Promise<{}>;
}

export interface ITemplatesPath {
    configSite: string;
    templatesFolderPath: string;
}

/**
 * Service for working with handlebars
 */
export class HandlebarsService implements IHandlebarsService {
    private _serviceScope: ServiceScope;
    private _cache: Dictionary<any>;
    private _hbs: any;
    private _loaded: boolean;

    /**
     * Default constructor
     * @param serviceScope the SPFx ServiceScope
     */
    constructor(serviceScope: ServiceScope) {
        this._serviceScope = serviceScope;
        this._cache = new Dictionary<any>();
        this._hbs = null;
        this._loaded = false;
    }

    /**
     * Loads the Handlebars JavaScript file (from https://cdnjs.cloudflare.com/ajax/libs/handlebars.js/4.0.11/handlebars.min.js")
     * @returns A promise which resolves when loaded
     */
    public loadHandlebars(): Promise<{}> {
        return new Promise<{}>((resolve, reject) => {
            if (this._loaded) {
                resolve({});
            }
            SPComponentLoader.loadScript(HANDLEBARSCDN, {}).then((val: any) => {
                this._hbs = val.default;
                HandlebarUtilities.registerHelpers(this._hbs);
                this._loaded = true;
                resolve({});
            }).catch(err => {
                reject(`Unable to load Handlebars: ${err}`);
            });
        });
    }

    /**
     * Adds a Handlebars helper function
     * @param name name of the function
     * @param func implementation of the function
     */
    public registerHelper(name: string, func: (args: any) => any): void {
        if (this._loaded) {
            this._hbs.registerHelper(name, func);
        } else {
            throw 'Handlebars not loaded';
        }
    }

    /**
     * Transforms data using a Handlebars template
     * @param templateUrl absolute URL of the template
     * @param data the data to transform
     * @returns a Promise with the resulting HTML
     */
    public transformTemplate(templateUrl: string, data: any): Promise<string> {
        let keysArray:Array<string>=Object.keys(data[0]);
        let slicedKeysArray=keysArray.slice(4);
        let item = () => {
            return new Promise<string>((resolve, reject) => {
                if (!templateUrl) {
                    reject(`Invalid templateUrl: '${templateUrl}`);
                }
                const transformed = this._cache.get(templateUrl.toLowerCase());
                if (transformed != null) {
                    const result = transformed(data);
                    resolve(result);
                }
                else {
                    this.loadHandlebars().then(() => {
                        const client = new SPHttpClient(this._serviceScope);
                        client.get(templateUrl, SPHttpClient.configurations.v1).then((response: SPHttpClientResponse) => {
                            if (response.status == 200) {
                                response.text().then((text) => {
                                    const template = this._hbs.compile(text);
                                    this._cache.add(templateUrl.toLowerCase(), template);
                                    const result = template(Object.keys(data[0]));
                                    resolve(result);
                                });
                            } else {
                                reject(`Unable to load template. HTTP status = ${response.status} ${response.statusText}`);
                            }
                        }).catch(err => {
                            reject(err);
                        });
                    });
                }
            });
        };
        debugger;
        return item();
    }

    /**
     * Transforms data using a handlebars template
     * @param templateString the Handlebars template text
     * @param data the data to transform
     * @returns a Promise with the resulting HTML
     */
    public transformString(templateString: string, data: any): Promise<string> {
        return new Promise<string>((resolve, reject) => {
            const templateHash = HandlebarsService.hashCode(templateString);
            const transformed = this._cache.get(`hash-${templateHash}`);
            if (transformed != null) {
                const result = transformed(data);
                resolve(result);
            } else {
                this.loadHandlebars().then(() => {
                    const template = this._hbs.compile(templateString);
                    try {
                        this._cache.add(`hash-${templateHash}`, template);
                        let html = template(data);
                        resolve(html);
                    } catch (error) {
                        reject(error);
                    }
                });
            }
        });
    }

    /**
     * Retrieves template paths
     * @param templateUrl absolute URL of the template
     * @param folderName the folder name
     * @returns an object with the configuration site and the templates folder path
     */
    public getTemplatesPath(templateUrl: string, folderName: string): { configSite: string, templatesFolderPath: string } {
        const sitesmanagedPath = "/sites/";
        const teamsmanagedPath = "/teams/";
        let configSite = "";
        let templatesFolderPath = "";

        if (templateUrl.indexOf(sitesmanagedPath) >= 0) {
            configSite = templateUrl.substring(0, templateUrl.indexOf("/", templateUrl.indexOf(sitesmanagedPath) + sitesmanagedPath.length));
            templatesFolderPath = templateUrl.substring(templateUrl.indexOf("/", templateUrl.indexOf(sitesmanagedPath) + sitesmanagedPath.length) + 1, templateUrl.length);
        }
        else if (templateUrl.indexOf(teamsmanagedPath) >= 0) {
            configSite = templateUrl.substring(0, templateUrl.indexOf("/", templateUrl.indexOf(teamsmanagedPath) + sitesmanagedPath.length));
            templatesFolderPath = templateUrl.substring(templateUrl.indexOf("/", templateUrl.indexOf(teamsmanagedPath) + sitesmanagedPath.length) + 1, templateUrl.length);
        }
        else {
            configSite = templateUrl.substring(0, templateUrl.indexOf("/", templateUrl.indexOf("//") + 2));
            templatesFolderPath = templateUrl.substring(templateUrl.indexOf("/", templateUrl.indexOf("//") + 2) + 1, templateUrl.length);
        }
        templatesFolderPath += folderName;
        return { configSite, templatesFolderPath };
    }

    /**
     * Create a hash value from a string
     * @param data the string to create the hash value from
     * @returns the hash value
     */
    public static hashCode(data: string): number {
        let hash = 0;
        if (data.length == 0) return hash;
        for (let i = 0; i < data.length; i++) {
            const char = data.charCodeAt(i);
            hash = ((hash << 5) - hash) + char;
            hash = hash & hash; // Convert to 32bit integer
        }
        return hash;
    }
}

/**
 * Exported service key
 */
export const HandlebarsServiceKey: ServiceKey<IHandlebarsService> = ServiceKey.create<IHandlebarsService>('ATHENA:HandlebarsService', HandlebarsService);