/// <reference types="node"/>
import * as assert from 'assert';
import 'jest';
import { LocalStorageCache } from '../cache/LocalStorageCache';

describe('LocalStorageCache', () => {
    it('create cache', () => {
        (<any>window).localStorage = {};
        const cache = new LocalStorageCache();
        assert.notEqual(cache.cache, undefined);
    });
});
