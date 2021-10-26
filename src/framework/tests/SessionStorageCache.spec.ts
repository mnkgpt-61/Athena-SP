/// <reference types="node"/>
import * as assert from 'assert';
import 'jest';
import { SessionStorageCache } from '../cache/SessionStorageCache';

describe('SessionStorageCache', () => {
    test('create cache', () => {
        (<any>window).sessionStorage = {};
        const cache = new SessionStorageCache();
        assert.notEqual(cache.cache, undefined);
    });
});
