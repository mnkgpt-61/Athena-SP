export enum Intervals {
    Year,
    Quarter,
    Month,
    Week,
    Day,
    Hour,
    Minute,
    Second
}
export class Utilities {
    public static loadCss(url: string, id: string, media: string = 'all'): void {
        var found = false;

        for (var i = 0; i < document.styleSheets.length; i++) {
            if (document.styleSheets[i].href === url) {
                found = true;
                break;
            }
        }

        if (!found) {
            if (!document.getElementById(id)) {
                const head = document.getElementsByTagName('head')[0];
                const link = document.createElement('link');
                link.id = id;
                link.rel = 'stylesheet';
                link.type = 'text/css';
                link.href = url;
                link.media = media;
                head.appendChild(link);
            }
        }
    }

    public static loadScript(url: string, id: string) {
        var found = false;
        for (var i = 0; i < document.scripts.length; i++) {
            if (document.scripts[i].src === url) {
                found = true;
                break;
            }
        }
        if (!found) {
            if (!document.getElementById(id)) {
                const head = document.getElementsByTagName('head')[0];
                const script = document.createElement('script');
                script.id = id;
                script.type = 'text/javascript';
                script.src = url;
                head.appendChild(script);
            }
        }
    }
    public static addViewPort(content: string) {
        const head = document.getElementsByTagName('head')[0];
        const viewport = document.createElement('meta');
        viewport.name = 'viewport';
        viewport.content = content;
        head.appendChild(viewport);
    }

    /* istanbul ignore next */
    public static ensureOfficeUiFabric(): void {
        Utilities.loadCss('https://static2.sharepointonline.com/files/fabric/office-ui-fabric-js/1.2.0/css/fabric.min.css', 'fabric.min.css');
        Utilities.loadCss('https://static2.sharepointonline.com/files/fabric/office-ui-fabric-js/1.2.0/css/fabric.components.min.css', 'fabric.components.min.css');
        Utilities.loadScript('https://static2.sharepointonline.com/files/fabric/office-ui-fabric-js/1.2.0/js/fabric.min.js', 'fabric.min.js');
        Utilities.loadCss('https://cdnjs.cloudflare.com/ajax/libs/owl-carousel/1.3.3/owl.carousel.min.css', 'owl.carousel.min.css');
    }
    public static dateAdd(date: Date, interval: Intervals, units: number): Date | undefined {
        var ret: Date | undefined = new Date(date.toString()); //don't change original date
        switch (interval) {
            case Intervals.Year: ret.setFullYear(ret.getFullYear() + units); break;
            case Intervals.Quarter: ret.setMonth(ret.getMonth() + 3 * units); break;
            case Intervals.Month: ret.setMonth(ret.getMonth() + units); break;
            case Intervals.Week: ret.setTime(ret.getTime() + units * 1000 * 60 * 60 * 24 * 7); break;
            case Intervals.Day: ret.setTime(ret.getTime() + units * 1000 * 60 * 60 * 24); break;
            case Intervals.Hour: ret.setTime(ret.getTime() + units * 1000 * 60 * 60); break;
            case Intervals.Minute: ret.setTime(ret.getTime() + units * 1000 * 60); break;
            case Intervals.Second: ret.setTime(ret.getTime() + units * 1000); break;
            default: ret = undefined; break;
        }
        return ret;
    }

    public static isNumber(num: any): boolean {
        const type = typeof (num);

        if (type === 'string') {
            if (!num.trim()) {
                return false;
            }
        } else if (type !== 'number') {
            return false;
        }

        return (num - num + 1) >= 0;
    }

    public static transformItems(items: any, pagesize: number): any {
        const result: any = [];
        let temp: any = [];
        items.forEach((elem: any, i: any) => {
            if (i > 0 && i % pagesize === 0) {
                result.push(temp);
                temp = [];
            }
            temp.push(elem);
        });
        if (temp.length > 0) {
            result.push(temp);
        }
        return result;
    }

    public static shuffleItems(items: any): any {
        for (var c = items.length - 1; c > 0; c--) {
            const b = Math.floor(Math.random() * (c + 1));
            const a = items[c];
            items[c] = items[b];
            items[b] = a;
        }
        return items;
    }

    public static TrimRightString(sourceString: string, searchString: string): string {
        let ares = sourceString;
        if (searchString !== undefined && searchString.length > 0 && sourceString !== undefined && sourceString.length > searchString.length && sourceString.substring(sourceString.length - searchString.length) === searchString) {
            ares = sourceString.substring(0, sourceString.length - searchString.length);
        }
        return ares;
    }

    public static padLeft(num: number, padChar: string, size: number): string {
        var text: string = num + "";
        return (String(padChar).repeat(size) + text).substr((size * -1), size);
    }

    public static getDate(): string {
        var t = new Date();
        return this.padLeft(t.getMinutes(), "0", 2) + ":" + this.padLeft(t.getSeconds(), "0", 2) + ":" + this.padLeft(t.getMilliseconds(), "0", 3);
    }

    /*
     Returns the current site collection URL - e.g. "https://yourdomain.sharepoint.com/sites/somesite"
     */
    public static getCurrentSiteCollectionUrl(): string {
        if (window && "location" in window && "protocol" in window.location && "pathname" in window.location && "host" in window.location) {
            let siteURL = window.location.protocol + "//" + window.location.host;
            const pathname = window.location.pathname;
            const sitesmanagedPath = "/sites/";
            const teamsmanagedPath = "/teams/";
            if (pathname.indexOf(sitesmanagedPath) >= 0) {
                if (pathname.indexOf("/", sitesmanagedPath.length) > 1) {
                    siteURL += pathname.substring(0, pathname.indexOf("/", sitesmanagedPath.length));
                } else {
                    siteURL += pathname;
                }
            } else {
                if (pathname.indexOf(teamsmanagedPath) >= 0) {
                    if (pathname.indexOf("/", teamsmanagedPath.length) > 1) {
                        siteURL += pathname.substring(0, pathname.indexOf("/", teamsmanagedPath.length));
                    } else {
                        siteURL += pathname;
                    }
                }
            }
            return siteURL;
        }
        return '';
    }

    public static IsNullOrEmpty(str: string): boolean {
        return str === undefined || str === null || str === "";
    }


    public static IsNotNullOrEmpty(str: string): boolean {
        return !Utilities.IsNullOrEmpty(str);
    }

    public static SimpleEncode(str: string): string {
        return str.split('<').join('&lt;').split('>').join('&gt;');
    }

    /*
 * Returns the Current Site relative Url
 *      "/sites/somesite/Pages/Home.aspx"
 * Note: 'https://contoso.sharepoint.com/' will return an empty string
 */
    public static getCurrentSiteRelativeCollectionUrl(): string {
        if (window && "location" in window && "protocol" in window.location && "pathname" in window.location && "host" in window.location) {
            let siteURL = "";
            const pathname = window.location.pathname;
            const sitesmanagedPath = "/sites/";
            const teamsmanagedPath = "/teams/";
            if (pathname.indexOf(sitesmanagedPath) >= 0) {
                if (pathname.indexOf("/", sitesmanagedPath.length) > 1) {
                    siteURL += pathname.substring(0, pathname.indexOf("/", sitesmanagedPath.length));
                } else {
                    siteURL += pathname;
                }
            } else {
                if (pathname.indexOf(teamsmanagedPath) >= 0) {
                    if (pathname.indexOf("/", teamsmanagedPath.length) > 1) {
                        siteURL += pathname.substring(0, pathname.indexOf("/", teamsmanagedPath.length));
                    } else {
                        siteURL += pathname;
                    }
                }
            }
            return siteURL;
        }
        return '';
    }

    /** utility function to check null or undefined */
    public static isNullOrUndefined = (value: any) => value === null || value === undefined;

   /* * @param {string} url
    * @return {string}
    */
   public static sanitizeUrl(url) {
       if (!url) {
           return "about:blank";
       }
       var invalidProtocolRegex = /^(%20|\s)*(javascript|data|vbscript)/im;
       var ctrlCharactersRegex = /[^\x20-\x7EÀ-ž]/gim;
       var urlSchemeRegex = /^([^:]+):/gm;
       var sanitizedUrl = url.replace(ctrlCharactersRegex, "").trim();
       if (this._isRelativeUrlWithoutProtocol(sanitizedUrl)) {
           return sanitizedUrl;
       }
       var urlSchemeParseResults = sanitizedUrl.match(urlSchemeRegex);
       if (!urlSchemeParseResults) {
           return sanitizedUrl;
       }
       var urlScheme = urlSchemeParseResults[0];
       if (invalidProtocolRegex.test(urlScheme)) {
           return "about:blank";
       }
    
       return sanitizedUrl;
   }
   
   public static _isRelativeUrlWithoutProtocol(url) {
       var relativeFirstCharacters = [".", "/"];
       return relativeFirstCharacters.indexOf(url[0]) > -1;
   }

}
