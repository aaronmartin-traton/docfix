import type { XmlElement } from '../xml/index.ts';
import type { RevisionStats } from './types.ts';
import { isWordElement } from './xml-util.ts';

export class RevisionCounter {
  ins = 0;
  del = 0;
  moveFrom = 0;
  moveTo = 0;
  rPrChange = 0;
  pPrChange = 0;
  tblChange = 0;

  record(element: XmlElement): void {
    if (!isWordElement(element)) return;

    const local = element.local;

    if (local === 'ins') this.ins += 1;
    else if (local === 'del') this.del += 1;
    else if (local === 'moveFrom') this.moveFrom += 1;
    else if (local === 'moveTo') this.moveTo += 1;
    else if (local === 'rPrChange') this.rPrChange += 1;
    else if (local === 'pPrChange') this.pPrChange += 1;
    else if (local === 'tblPrChange' || local === 'trPrChange' || local === 'tcPrChange') this.tblChange += 1;
  }

  result(): RevisionStats {
    return {
      ins: this.ins,
      del: this.del,
      moveFrom: this.moveFrom,
      moveTo: this.moveTo,
      rPrChange: this.rPrChange,
      pPrChange: this.pPrChange,
      tblChange: this.tblChange,
    };
  }
}
