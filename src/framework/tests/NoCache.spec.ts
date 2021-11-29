/// <reference types="node"/>
import 'jest';
import * as assert from 'assert';
import { NoCache } from '../cache/NoCache';

describe('NoCache', () => {
    let cache: NoCache;

    beforeEach(() => {
        cache = new NoCache();
    });

    test('add item without expiration', () => {
        cache.add('item', 'value');
        assert.equal(cache.exists('item'), false);
    });

    test('delete item', () => {
        cache.delete('item');
        assert.equal(cache.exists('item'), false);
    });

    test('get item', () => {
        assert.equal(cache.get('item'), null);
    });
});
