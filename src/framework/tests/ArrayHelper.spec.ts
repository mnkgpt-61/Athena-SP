/// <reference types="node"/>
import 'jest';
import * as assert from 'assert';
import { ArrayHelper } from '../ArrayHelper';

describe('ArrayHelper', () => {
    test('check sorted object', () => {
        let ah: ArrayHelper = new ArrayHelper();
        let array: any[] = [];
        array.push({ key: "item2", value: "value2", description: "lorem" });
        array.push({ key: "item3", value: "value3", description: "lorem" });
        array.push({ key: "item1", value: "value1", description: "lorem" });
        array.push({ key: "item3", value: "value3a", description: "lorem" });
        array.push({ key: "item5", value: "value5", description: "lorem" });
        array.push({ key: "item4", value: "value4", description: "lorem" });
        let array2 = ah.sortByKey(array, "key");
        assert.equal(array2[0]["value"], "value1");
    });
});
