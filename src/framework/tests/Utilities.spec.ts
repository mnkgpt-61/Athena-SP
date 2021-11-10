/// <reference types="node"/>
import * as assert from "assert";
import "jest";
import { Intervals, Utilities } from '../Utilities';
import matchMediaPolyfill from "mq-polyfill";
import { eq } from "lodash";

function setWindowLocation(location: string) {
    window.location = Object.assign(new URL(location), {
        ancestorOrigins: undefined,
        assign: jest.fn(),
        reload: jest.fn(),
        replace: jest.fn()
    });
}

describe("Utilities", () => {
    beforeEach(() => {
    });

    afterEach(() => {
    });

    test("loadCss", () => {
        let url: string = "https://microsoft.com/file.css";
        let urlname: string = "file.css";
        let spy1 = jest.spyOn(document, "createElement");
        Utilities.loadCss(url, urlname);
        expect(document.createElement).toBeCalledWith("link");
        spy1.mockRestore();

        spy1 = jest.spyOn(document, "createElement");
        // let styles: { href: string }[] = [{ "href": url }]
        let spy2 = jest.spyOn(document, "styleSheets", "get");
        spy2.mockReturnValue([{ "href": url }] as any);
        Utilities.loadCss(url, urlname);
        expect(document.createElement).toBeCalledTimes(0);
        spy1.mockRestore();
        spy2.mockRestore();
    });

    test("loadScript", () => {
        let url: string = "https://microsoft.com/file.js";
        let urlname: string = "file.js";
        let spy1 = jest.spyOn(document, "createElement");
        Utilities.loadScript(url, urlname);
        expect(document.createElement).toBeCalledWith("script");
        spy1.mockRestore();

        spy1 = jest.spyOn(document, "createElement");
        let spy2 = jest.spyOn(document, "scripts", "get");
        spy2.mockReturnValue([{ "src": url }] as any);
        Utilities.loadScript(url, urlname);
        expect(document.createElement).toBeCalledTimes(0);
        spy1.mockRestore();
        spy2.mockRestore();
    });

    test("addViewPort", () => {
        let content: string = "SPFx Test";
        let spy1 = jest.spyOn(document, "getElementsByTagName");
        let spy2 = jest.spyOn(document, "createElement");
        Utilities.addViewPort(content);
        expect(document.getElementsByTagName).toBeCalledWith("head");
        expect(document.createElement).toBeCalledWith("meta");
        spy1.mockRestore();
        spy2.mockRestore();
    });

    test("ensureOfficeUiFabric", () => {
        let spy = jest.spyOn(document, "createElement");
        Utilities.ensureOfficeUiFabric();
        expect(document.createElement).toBeCalledTimes(4);
        spy.mockRestore();
    });

    test("dateAdd", () => {
        let d: Date = new Date(Date.parse("2021-11-30T01:02:03.000Z"));
        let d2: Date = new Date(Date.parse("2021-11-30T01:02:03.000Z"));
        expect(Utilities.dateAdd(d, Intervals.Year, 1).getFullYear()).toEqual(d2.getFullYear() + 1);

        d2 = new Date(Date.parse("2021-11-30T01:02:03.000Z"));
        d2.setMonth(d2.getMonth() + 3);
        expect(Utilities.dateAdd(d, Intervals.Quarter, 1).getMonth()).toEqual(d2.getMonth());

        d2 = new Date(Date.parse("2021-11-30T01:02:03.000Z"));
        d2.setMonth(d.getMonth() + 1);
        expect(Utilities.dateAdd(d, Intervals.Month, 1).getMonth()).toEqual(d2.getMonth());

        d2 = new Date(Date.parse("2021-11-30T01:02:03.000Z"));
        expect(Utilities.dateAdd(d, Intervals.Week, 1).getTime()).toEqual(d2.getTime() + 1000 * 60 * 60 * 24 * 7);
        expect(Utilities.dateAdd(d, Intervals.Day, 1).getTime()).toEqual(d2.getTime() + 1000 * 60 * 60 * 24 * 1);
        expect(Utilities.dateAdd(d, Intervals.Hour, 1).getTime()).toEqual(d2.getTime() + 1000 * 60 * 60);
        expect(Utilities.dateAdd(d, Intervals.Minute, 1).getTime()).toEqual(d2.getTime() + 1000 * 60);
        expect(Utilities.dateAdd(d, Intervals.Second, 1).getTime()).toEqual(d2.getTime() + 1000);
        expect(Utilities.dateAdd(d, undefined, 1)).toEqual(undefined);
    });

    test("isNumber", () => {
        expect(Utilities.isNumber(10)).toEqual(true);
        expect(Utilities.isNumber("10")).toEqual(true);
        expect(Utilities.isNumber("Orange")).toEqual(false);
        expect(Utilities.isNumber(null)).toEqual(false);
        expect(Utilities.isNumber("")).toEqual(false);
    });

    test("transformItems", () => {
        let fruits: string[] = ['Apple', 'Orange', 'Banana'];
        expect(JSON.stringify(Utilities.transformItems(fruits, 2))).toEqual('[["Apple","Orange"],["Banana"]]');
    });

    test("shuffleItems", () => {
        let fruits: string[] = ['Apple', 'Orange', 'Banana'];
        expect(Utilities.shuffleItems(fruits).length).toEqual(3);
    });

    test("TrimRightString", () => {
        expect(Utilities.TrimRightString("testxx", "xx")).toEqual("test");
        expect(Utilities.TrimRightString("test  ", " ")).toEqual("test ");
    });

    test("padLeft", () => {
        expect(Utilities.padLeft(10, "0", 4)).toEqual("0010");
        expect(Utilities.padLeft(10, "0", 2)).toEqual("10");
        expect(Utilities.padLeft(1, "0", 2)).toEqual("01");
    });

    test("getDate", () => {
        expect(Utilities.getDate()[2]).toEqual(":");
        expect(Utilities.getDate()[5]).toEqual(":");
        expect(Utilities.getDate().length).toEqual("00:00:000".length);
    });

    test("IsNullOrEmpty", () => {
        expect(Utilities.IsNullOrEmpty(null)).toEqual(true);
        expect(Utilities.IsNullOrEmpty("")).toEqual(true);
        expect(Utilities.IsNullOrEmpty("test")).toEqual(false);
    });

    test("IsNotNullOrEmpty", () => {
        expect(Utilities.IsNotNullOrEmpty(null)).toEqual(false);
        expect(Utilities.IsNotNullOrEmpty("")).toEqual(false);
        expect(Utilities.IsNotNullOrEmpty("test")).toEqual(true);
    });

    test("SimpleEncode", () => {
        expect(Utilities.SimpleEncode("test")).toEqual("test");
        expect(Utilities.SimpleEncode("<p>test</p>")).toEqual("&lt;p&gt;test&lt;/p&gt;");
    });

    test("getCurrentSiteCollectionUrl", () => {
        let savedLocation = window.location;
        delete window.location;
        setWindowLocation("https://domain.sharepoint.com/sites/somesite");
        expect(Utilities.getCurrentSiteCollectionUrl()).toEqual("https://domain.sharepoint.com/sites/somesite");
        setWindowLocation("https://domain.sharepoint.com/sites/somesite/documents");
        expect(Utilities.getCurrentSiteCollectionUrl()).toEqual("https://domain.sharepoint.com/sites/somesite");
        setWindowLocation("https://domain.sharepoint.com/sites/somesite/sitepages/home.aspx");
        expect(Utilities.getCurrentSiteCollectionUrl()).toEqual("https://domain.sharepoint.com/sites/somesite");
        setWindowLocation("https://domain.sharepoint.com/teams/somesite");
        expect(Utilities.getCurrentSiteCollectionUrl()).toEqual("https://domain.sharepoint.com/teams/somesite");
        setWindowLocation("https://domain.sharepoint.com/teams/somesite/documents");
        expect(Utilities.getCurrentSiteCollectionUrl()).toEqual("https://domain.sharepoint.com/teams/somesite");
        setWindowLocation("https://domain.sharepoint.com/teams/somesite/sitepages/home.aspx");
        expect(Utilities.getCurrentSiteCollectionUrl()).toEqual("https://domain.sharepoint.com/teams/somesite");
        delete window.location;
        expect(Utilities.getCurrentSiteCollectionUrl()).toEqual("");
        window.location = savedLocation;
    });

    test("getCurrentSiteRelativeCollectionUrl", () => {
        let savedLocation = window.location;
        delete window.location;
        setWindowLocation("https://domain.sharepoint.com/sites/somesite");
        expect(Utilities.getCurrentSiteRelativeCollectionUrl()).toEqual("/sites/somesite");
        setWindowLocation("https://domain.sharepoint.com/sites/somesite/documents");
        expect(Utilities.getCurrentSiteRelativeCollectionUrl()).toEqual("/sites/somesite");
        setWindowLocation("https://domain.sharepoint.com/sites/somesite/sitepages/home.aspx");
        expect(Utilities.getCurrentSiteRelativeCollectionUrl()).toEqual("/sites/somesite");
        setWindowLocation("https://domain.sharepoint.com/teams/somesite");
        expect(Utilities.getCurrentSiteRelativeCollectionUrl()).toEqual("/teams/somesite");
        setWindowLocation("https://domain.sharepoint.com/teams/somesite/documents");
        expect(Utilities.getCurrentSiteRelativeCollectionUrl()).toEqual("/teams/somesite");
        setWindowLocation("https://domain.sharepoint.com/teams/somesite/sitepages/home.aspx");
        expect(Utilities.getCurrentSiteRelativeCollectionUrl()).toEqual("/teams/somesite");
        delete window.location;
        expect(Utilities.getCurrentSiteRelativeCollectionUrl()).toEqual("");
        window.location = savedLocation;
    });

});
