/// <reference types="node"/>
import 'jest';
import * as assert from 'assert';
import { BrowserStorageCache } from '../cache/BrowserStorageCache';

// Storage Mock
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

declare var global;

describe('BrowserStorageCache', () => {
    let cache: BrowserStorageCache;

    beforeEach(() => {
        (<any>global).Storage = {};
        cache = new BrowserStorageCache();
        cache.cache = storageMock();
    });


    test('create cache without any storage', () => {
        (<any>global).Storage = undefined;
        cache = new BrowserStorageCache();
        assert.equal(cache.cache, undefined);
    });

    // ***** ADD
    test('add item without expiration', () => {
        (<any>global).Storage = {};
        cache = new BrowserStorageCache();
        cache.cache = storageMock();
        cache.add('item', 'value');
        assert.equal(cache.cache.getItem('item'), 'value');
    });

    test('add item without expiration, and no defined cache', () => {
        cache = new BrowserStorageCache();
        assert.throws(() => { cache.add('item', 'value'); }, Error, 'Cache not defined');
    });

    test('add item without expiration, should not add expiration item', () => {
        cache.add('item', 'value');
        assert.equal(cache.cache.length, 1);
    });

    test('add item with expiration', () => {
        const exp = new Date(Date.now() + 1000);
        cache.add('item', 'value', exp);
        assert.equal(cache.cache.getItem('item'), 'value');
    });

    test('add item with expiration, should add expiration item', () => {
        const exp = new Date(Date.now() + 1000);
        cache.add('item', 'value', exp);
        assert.equal(cache.cache.length, 2);
    });

    test('add item without storage support', () => {
        (<any>global).Storage = undefined;
        cache = new BrowserStorageCache();
        cache.add('item', 'value');
        assert.equal(cache.cache, undefined);
    });

    // ***** DELETE
    test('delete item without expiration', () => {
        cache.add('item', 'value');
        cache.delete('item');
        assert.equal(cache.cache.length, 0);
    });

    test('delete item with expiration', () => {
        const exp = new Date(Date.now() + 1000);
        cache.add('item', 'value', exp);
        cache.delete('item');
        assert.equal(cache.cache.length, 0);
    });

    test('delete item with expired expiration', () => {
        const exp = new Date(Date.now() - 1000);
        cache.add('item', 'value', exp);
        cache.delete('item');
        assert.equal(cache.cache.length, 0);
    });

    test('delete cache without any storage support', () => {
        (<any>global).Storage = undefined;
        cache = new BrowserStorageCache();
        cache.delete('item');
    });

    test('delete item, and no defined cache', () => {
        cache = new BrowserStorageCache();
        assert.throws(() => { cache.delete('item'); }, Error, 'Cache not defined');
    });

    // ***** GET
    test('get item without any storage support', () => {
        (<any>global).Storage = undefined;
        cache = new BrowserStorageCache();
        const i = cache.get('item');
        assert.equal(i, null);
    });

    test('get item without expiration', () => {
        cache.add('item', 'value');
        const i = cache.get('item');
        assert.equal(i, 'value');
    });

    test('get item with expiration', () => {
        const exp = new Date(Date.now() + 1000);
        cache.add('item', 'value', exp);
        const i = cache.get('item');
        assert.equal(i, 'value');
    });

    test('get item with expired expiration', () => {
        const exp = new Date(Date.now() - 1000);
        cache.add('item', 'value', exp);
        const i = cache.get('item');
        assert.equal(i, null);
    });

    test('get item, and no defined cache', () => {
        cache = new BrowserStorageCache();
        assert.throws(() => { cache.get('item'); }, Error, 'Cache not defined');
    });

    // ***** EXIST
    test('item exists without expiration', () => {
        cache.add('item', 'value');
        assert.equal(cache.exists('item'), true);
    });

    test('item exists with expiration', () => {
        const exp = new Date(Date.now() + 1000);
        cache.add('item', 'value', exp);
        assert.equal(cache.exists('item'), true);
    });

    test('item exists with expired expiration', () => {
        const exp = new Date(Date.now() - 1000);
        cache.add('item', 'value', exp);
        assert.equal(cache.exists('item'), false);
    });

    test('exists item, and no defined cache', () => {
        cache = new BrowserStorageCache();
        assert.throws(() => { cache.exists('item'); }, Error, 'Cache not defined');
    });

    test('item exists without any storage support', () => {
        (<any>global).Storage = undefined;
        cache = new BrowserStorageCache();
        assert.equal(cache.exists('item'), false);
    });
});
