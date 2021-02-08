import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { BrowserUtilities } from './BrowserUtilities';

/**
 * The base interface that all web part property interfaces should inherit from
 */
export interface IAthenaBaseProperties {
    template?: string;
}

export { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
/**
 * Base WebPart class, inheriting from defatult SPFx BaseClientSideWebPart
 */
export abstract class AthenaBaseWebPart<T extends IAthenaBaseProperties> extends BaseClientSideWebPart<T> {

    /** 
     * Default constructor
     */
    constructor() {
        super();
    }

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