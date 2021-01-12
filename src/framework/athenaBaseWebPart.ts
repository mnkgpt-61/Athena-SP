import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
// import { IHandlebarsService, handlebarsServiceKey } from "../services/handleBarsService";
// import { IStorageEntityBaseService } from "../services/storageEntityBaseService";
// import { IAsiaConfiguration } from "../services/IAsiaConfiguration";
// import { AsiaConfigServiceKey } from "../services/configurationService";
// import { BrowserUtilities } from '@asia/asia-lib-core-sp/lib/BrowserUtilities';
import { AppInsights } from 'applicationinsights-js';
import { BrowserUtilities } from './BrowserUtilities';

/**
 * The base interface that all ASIA web part property interfaces should inherit from
 */
export interface IAthenaBaseProperties {
    template?: string;
}

export { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
/**
 * Base ASIA WebPart class, inheriting from defatult SPFx BaseClientSideWebPart
 */
export abstract class AthenaBaseWebPart<T extends IAthenaBaseProperties> extends BaseClientSideWebPart<T> {

    /** The deejs configuration */
    // protected configService: IStorageEntityBaseService<IAsiaConfiguration>;
    // protected handlebarsService: IHandlebarsService;
    /** 
     * Default constructor
     */
    constructor() {
        super();
    }

    /**
     * OnInit method, that loads the required CSS files
     */
    // protected onInit(): Promise<void> {
    //     this.context.serviceScope.whenFinished(() => {
    //         this.configService = this.context.serviceScope.consume(AsiaConfigServiceKey);
    //         this.handlebarsService = this.context.serviceScope.consume(handlebarsServiceKey);
    //     });
    //     return this.configService.load().then(() => {
    //         return super.onInit();
    //     }).catch(err => {
    //         console.error(`Failed to load config: ${err}`);
    //         AppInsights.trackException(new Error(err));
    //         return super.onInit();
    //     });
    // }

    /**
     * Transforms data using HBS
     * @param templateUrl URL to HBS template
     * @param data Arbitrary data
     */
    // public transformTemplate(templateUrl: string, data: any): Promise<string> {
    //     return this.handlebarsService.transformTemplate(this.configService.settings().template + templateUrl, data);
    // }
    /**
     * Returns true if hosted, such as in the mobile app etc
     */
    public isWebViewHosted(): boolean {
        return BrowserUtilities.isWebViewHosted();
    }

    // Check if webpart is opened in a mobile view
    public isMobileView(): boolean {
        return BrowserUtilities.isMobileWebView();
    }
}