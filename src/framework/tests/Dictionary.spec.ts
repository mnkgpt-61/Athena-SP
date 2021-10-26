/// <reference types="node"/>
import * as assert from "assert";
import "jest";
import { Dictionary, ITypedHash } from "../Dictionary";

function storageMock() {
    var storage = {};

    return {
        setItem: (key, value) => {
            storage[key] = value || '';
        },
        getItem: (key) => {
            return key in storage ? storage[key] : null;
        },
        removeItem: (key) => {
            delete storage[key];
        },
        get length() {
            return Object.keys(storage).length;
        },
        key: (i) => {
            var keys = Object.keys(storage);
            return keys[i] || null;
        },
        clear: () => {
            storage = {};
        }
    };
}

describe("Dictionary", () => {
    test("Get Nonexistant item", () => {
        let d = new Dictionary<any>();
        const item = d.get("item");
        assert.equal(item, null);
    });

    test("Get existing item", () => {
        let d = new Dictionary<any>();
        d.add("item1", "value1");
        assert.equal(d.get("item1"), "value1");
    });

    test("Add item", () => {
        let d = new Dictionary<any>();
        d.add("item1", "value1");
        assert.equal(d.get("item1"), "value1");
    });

    test("Merge items", () => {
        let d = new Dictionary<any>();
        const h: ITypedHash<any> = { "item3": "value3", "item4": "value4" };
        d.add("item1", "value1");
        d.add("item2", "value2");
        d.merge(h);
        console.log("-> " + JSON.stringify(d));
        assert.equal(d.get("item3"), "value3");
    });

    test("Remove items", () => {
        let d = new Dictionary<any>();
        d.add("item1", "value1");
        d.add("item2", "value2");
        d.remove("item2");
        assert.equal(d.count(), 1);
    });

    test("GetKeys", () => {
        let d = new Dictionary<any>();
        d.add("item1", "value1");
        d.add("item2", "value2");
        assert.equal(d.getKeys().length, 2);
    });

    test("GetValues", () => {
        let d = new Dictionary<any>();
        d.add("item1", "value1");
        d.add("item2", "value2");
        assert.equal(d.getValues().length, 2);
    });

    test("GetCount", () => {
        let d = new Dictionary<any>();
        d.add("item1", "value1");
        d.add("item2", "value2");
        assert.equal(d.count(), 2);
    });


    test("Clear", () => {
        let d = new Dictionary<any>();
        d.add("item1", "value1");
        d.add("item2", "value2");
        d.clear();
        assert.equal(d.count(), 0);
    });

});
