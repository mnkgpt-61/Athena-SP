/// <reference types="node"/>
import { getHighContrastNoAdjustStyle } from "@uifabric/styling";
import * as assert from "assert";
import "jest";
import { DeviceName, BrowserUtilities } from "../BrowserUtilities";
import matchMediaPolyfill from "mq-polyfill";

function setWindowLocation(location: string) {
    window.location = Object.assign(new URL(location), {
        ancestorOrigins: undefined,
        assign: jest.fn(),
        reload: jest.fn(),
        replace: jest.fn()
    });
}

describe("BrowserUtilities", () => {
    let userAgent;
    let savedLocation = window.location;

    beforeEach(() => {
        delete window.location;
    });

    afterEach(() => {
        window.location = savedLocation;
    });

    test("isTeamsWebView - IPhone", () => {
        userAgent = jest.spyOn(navigator, "userAgent", "get");
        userAgent.mockReturnValue("Mozilla/5.0 (iPhone; CPU iPhone OS 10_3 like Mac OS X) AppleWebKit/603.1.23 (KHTML, like Gecko) Version/10.0 Mobile/14E5239e Safari/602.1");
        setWindowLocation("https://microsoft.com");
        assert.equal(BrowserUtilities.isTeamsWebView(), false);
        userAgent.mockRestore();
    });

    test("isTeamsWebView - Teams Web View", () => {
        userAgent = jest.spyOn(navigator, "userAgent", "get");
        userAgent.mockReturnValue("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Teams/1.2.00.34161 Chrome/66.0.3359.181 Electron/3.1.13 Safari/537.36");
        setWindowLocation("https://microsoft.com");
        assert.equal(BrowserUtilities.isTeamsWebView(), true);
        userAgent.mockRestore();
    });

    test("isTeamsWebView - TeamsWebView Querystring", () => {
        userAgent = jest.spyOn(navigator, "userAgent", "get");
        userAgent.mockReturnValue("Mozilla/5.0 (iPhone; CPU iPhone OS 10_3 like Mac OS X) AppleWebKit/603.1.23 (KHTML, like Gecko) Version/10.0 Mobile/14E5239e Safari/602.1");
        setWindowLocation("https://microsoft.com?env=TeamsWebView");
        assert.equal(BrowserUtilities.isTeamsWebView(), true);
        userAgent.mockRestore();
    });

    test("isMobileWebView - Windows Edge", () => {
        userAgent = jest.spyOn(navigator, "userAgent", "get");
        userAgent.mockReturnValue("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/95.0.4638.54 Safari/537.36 Edg/95.0.1020.30");
        setWindowLocation("https://microsoft.com");
        assert.equal(BrowserUtilities.isMobileWebView(), false);
        userAgent.mockRestore();
    });

    test("isMobileWebView - Windows Edge - MSAppHost", () => {
        userAgent = jest.spyOn(navigator, "userAgent", "get");
        userAgent.mockReturnValue("Mozilla/5.0 (Windows NT 10.0; Win64; x64; MSAppHost/3.0) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/95.0.4638.54 Safari/537.36 Edg/95.0.1020.30");
        setWindowLocation("https://microsoft.com");
        assert.equal(BrowserUtilities.isMobileWebView(), true);
        userAgent.mockRestore();
    });

    test("isMobileWebView - Windows Edge - MobileWebView Querystring", () => {
        userAgent = jest.spyOn(navigator, "userAgent", "get");
        userAgent.mockReturnValue("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/95.0.4638.54 Safari/537.36 Edg/95.0.1020.30 WebView");
        setWindowLocation("https://microsoft.com?env=MobileWebView");
        assert.equal(BrowserUtilities.isMobileWebView(), true);
        userAgent.mockRestore();
    });

    test("isEmbedded - Windows Edge", () => {
        userAgent = jest.spyOn(navigator, "userAgent", "get");
        userAgent.mockReturnValue("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/95.0.4638.54 Safari/537.36 Edg/95.0.1020.30");
        setWindowLocation("https://microsoft.com");
        assert.equal(BrowserUtilities.isEmbedded(), false);
        userAgent.mockRestore();
    });

    test("isEmbedded - Embedded Querystring", () => {
        userAgent = jest.spyOn(navigator, "userAgent", "get");
        userAgent.mockReturnValue("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/95.0.4638.54 Safari/537.36 Edg/95.0.1020.30");
        setWindowLocation("https://microsoft.com?env=Embedded");
        assert.equal(BrowserUtilities.isEmbedded(), true);
        userAgent.mockRestore();
    });

    test("isWebViewHosted", () => {
        userAgent = jest.spyOn(navigator, "userAgent", "get");
        userAgent.mockReturnValue("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/95.0.4638.54 Safari/537.36 Edg/95.0.1020.30");
        setWindowLocation("https://microsoft.com?env=WebView");
        assert.equal(BrowserUtilities.isWebViewHosted(), true);
        userAgent.mockRestore();
    });

    test("getResolutionBasedOnDevice - 450", () => {
        matchMediaPolyfill(window);
        window.resizeTo = function resizeTo(width, height) {
            Object.assign(this, {
                innerWidth: width,
                innerHeight: height,
                outerWidth: width,
                outerHeight: height,
            }).dispatchEvent(new this.Event("resize"));
        };
        window.resizeTo(450, 400);
        assert.equal(BrowserUtilities.getResolutionBasedOnDevice(), DeviceName.MobileLandscape);
    });

    test("getResolutionBasedOnDevice - 2048", () => {
        matchMediaPolyfill(window);
        window.resizeTo = function resizeTo(width, height) {
            Object.assign(this, {
                innerWidth: width,
                innerHeight: height,
                outerWidth: width,
                outerHeight: height,
            }).dispatchEvent(new this.Event("resize"));
        };
        window.resizeTo(2048, 400);
        assert.equal(BrowserUtilities.getResolutionBasedOnDevice(), DeviceName.Desktop);
    });
});
