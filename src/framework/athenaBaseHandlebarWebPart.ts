import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IHandlebarsService, handlebarsServiceKey } from "../services/HandleBarsService";
// import { IStorageEntityBaseService } from "../services/storageEntityBaseService";
// import { AppInsights } from 'applicationinsights-js';
import { BrowserUtilities } from './BrowserUtilities';
import { Utilities } from './Utilities';

/**
 * The base interface that all web part property interfaces should inherit from
 */
export interface IAthenaBaseHandlebarProperties {
    templateFolder: string;
    templateName: string;
}

export { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

/**
 * Base WebPart class, inheriting from defatult SPFx BaseClientSideWebPart
 */
export abstract class AthenaBaseHandlebarWebPart<T extends IAthenaBaseHandlebarProperties> extends BaseClientSideWebPart<T> {
    protected handlebarsService: IHandlebarsService;

    /** 
     * Default constructor
     */
    constructor() {
        super();
    }

    /**
     * OnInit method, that loads the required handlebar files
     */
    protected onInit(): Promise<void> {
        this.context.serviceScope.whenFinished(() => {
            this.handlebarsService = this.context.serviceScope.consume(handlebarsServiceKey);
            return super.onInit();
        });
        return super.onInit();
    }

    /**
     * Transforms data using handlebars
     * @param data Arbitrary data
     * @param templateUrl SharePoint URL to handlebar template - if not provided, then the webpart properties templateFolder/templateName are used
     */
    public transformTemplate(data: any, templateUrl?: string): Promise<string> {
        if (templateUrl === undefined) {
            return this.handlebarsService.transformTemplate(Utilities.TrimRightString(this.properties.templateFolder.trim(), "/") + this.properties.templateName.trim(), data);
        }
        else
        {
            return this.handlebarsService.transformTemplate(templateUrl, data);
        }
    }

    /**
     * Transforms data using handlebars
     * @param data arbitrary data
     * @param templateString handlebar template as a string
     */
    public transformString(data: any, templateString: string): Promise<string> {
        return this.handlebarsService.transformString(templateString, data);
    }

    /**
     * Returns true if hosted, such as in the mobile app etc
     */
    public isWebViewHosted(): boolean {
        return BrowserUtilities.isWebViewHosted();
    }

    /**
     * Returns true if opened in a mobile view
     */
    public isMobileView(): boolean {
        return BrowserUtilities.isMobileWebView();
    }
}