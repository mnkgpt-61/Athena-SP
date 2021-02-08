export interface IArrayHelper {
    sortByKey(array: Object[], key: string): Object[];
  }
  
  export class ArrayHelper implements IArrayHelper {
    constructor() {
    }
  
    //return a new array that is sorted by the object key of an array of objects
    public sortByKey(array: Object[], key: string) {
      return array.sort((a, b) => {
        var x = a[key]; var y = b[key];
        return ((x < y) ? -1 : ((x > y) ? 1 : 0));
      });
    }
  }
  