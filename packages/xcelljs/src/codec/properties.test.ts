import { describe, expect, it } from 'vitest';

import { CorePropertiesPart, ExtendedPropertiesPart } from './properties';

const NS =
  'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
  'xmlns:dc="http://purl.org/dc/elements/1.1/" ' +
  'xmlns:dcterms="http://purl.org/dc/terms/" ' +
  'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"';

function part(inside: string): CorePropertiesPart {
  return CorePropertiesPart.parse(
    `<cp:coreProperties ${NS}>${inside}</cp:coreProperties>`,
  );
}

describe('the document properties part', () => {
  it('reads what it holds', () => {
    const held = part(
      '<dc:creator>Me</dc:creator><dc:title>T</dc:title>' +
        '<dc:subject>S</dc:subject><dc:description>D</dc:description>' +
        '<cp:keywords>k</cp:keywords><cp:category>C</cp:category>' +
        '<cp:lastModifiedBy>Her</cp:lastModifiedBy>' +
        '<dc:language>ko-KR</dc:language><cp:revision>7</cp:revision>' +
        '<cp:contentStatus>Draft</cp:contentStatus>' +
        '<cp:lastPrinted>2016-09-27T00:00:00Z</cp:lastPrinted>' +
        '<dcterms:created xsi:type="dcterms:W3CDTF">1985-09-30T00:00:00Z</dcterms:created>' +
        '<dcterms:modified xsi:type="dcterms:W3CDTF">2020-01-02T03:04:05Z</dcterms:modified>',
    ).read();
    expect(held).toEqual({
      creator: 'Me',
      title: 'T',
      subject: 'S',
      description: 'D',
      keywords: 'k',
      category: 'C',
      lastModifiedBy: 'Her',
      language: 'ko-KR',
      revision: '7',
      contentStatus: 'Draft',
      lastPrinted: new Date('2016-09-27T00:00:00Z'),
      created: new Date('1985-09-30T00:00:00Z'),
      modified: new Date('2020-01-02T03:04:05Z'),
    });
  });

  it('keeps a revision the file spells its own way', () => {
    // The part's own type is text (ECMA-376 Part 2 §11.3), so what the
    // file says is what it says — Excel writes a number there.
    expect(part('<cp:revision>1.5</cp:revision>').read().revision).toBe('1.5');
    const held = part('<cp:revision>3</cp:revision>');
    held.set({ revision: '4', language: 'ko-KR', contentStatus: 'Final' });
    const written = held.serialize();
    expect(written).toContain('<cp:revision>4</cp:revision>');
    expect(written).toContain('<dc:language>ko-KR</dc:language>');
    expect(written).toContain('<cp:contentStatus>Final</cp:contentStatus>');
    held.set({ revision: null, contentStatus: null });
    expect(held.read()).toEqual({ language: 'ko-KR' });
    expect(held.serialize()).not.toContain('<cp:revision>');
  });

  it('leaves out a date it cannot read', () => {
    expect(part('<dcterms:created>when</dcterms:created>').read()).toEqual({});
  });

  it('changes the text of an element and leaves the rest alone', () => {
    const held = part(
      '<!-- kept --><dc:creator>Me</dc:creator>' +
        '<cp:version>3</cp:version><cp:contentType>x</cp:contentType>',
    );
    held.set({ creator: 'You' });
    expect(held.read().creator).toBe('You');
    const written = held.serialize();
    expect(written).toContain('<dc:creator>You</dc:creator>');
    // Fields xcelljs does not model stay as they were written.
    expect(written).toContain('<cp:version>3</cp:version>');
    expect(written).toContain('<cp:contentType>x</cp:contentType>');
    expect(written).toContain('<!-- kept -->');
  });

  it('fills an element that was written empty, attributes and all', () => {
    const held = part('<dcterms:created xsi:type="dcterms:W3CDTF"/>');
    held.set({ created: new Date('2020-01-02T03:04:05.678Z') });
    // What was set is what it says, down to the millisecond; the file
    // holds the second.
    expect(held.read().created).toEqual(new Date('2020-01-02T03:04:05.678Z'));
    expect(held.serialize()).toBe(
      `<cp:coreProperties ${NS}>` +
        '<dcterms:created xsi:type="dcterms:W3CDTF">2020-01-02T03:04:05Z</dcterms:created>' +
        '</cp:coreProperties>',
    );
  });

  it('adds what the part does not hold, in the namespace it needs', () => {
    const held = part('<dc:creator>Me</dc:creator>');
    held.set({ title: 'T', created: new Date('2020-01-02T03:04:05Z') });
    expect(held.serialize()).toBe(
      `<cp:coreProperties ${NS}>` +
        '<dc:creator>Me</dc:creator><dc:title>T</dc:title>' +
        '<dcterms:created xsi:type="dcterms:W3CDTF">2020-01-02T03:04:05Z</dcterms:created>' +
        '</cp:coreProperties>',
    );
  });

  it('declares a prefix the part itself does not', () => {
    // openpyxl declares the namespaces on each element rather than on the
    // root, so a field added to such a part brings its own.
    const held = CorePropertiesPart.parse(
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties">' +
        '<dc:creator xmlns:dc="http://purl.org/dc/elements/1.1/">openpyxl</dc:creator>' +
        '</cp:coreProperties>',
    );
    expect(held.read().creator).toBe('openpyxl');
    held.set({ title: 'T', modified: new Date('2020-01-02T03:04:05Z') });
    const written = held.serialize();
    expect(written).toContain(
      '<dc:title xmlns:dc="http://purl.org/dc/elements/1.1/">T</dc:title>',
    );
    expect(written).toContain(
      '<dcterms:modified xmlns:dcterms="http://purl.org/dc/terms/" ' +
        'xsi:type="dcterms:W3CDTF" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">',
    );
    // What was there keeps its own spelling.
    expect(written).toContain(
      '<dc:creator xmlns:dc="http://purl.org/dc/elements/1.1/">openpyxl</dc:creator>',
    );
  });

  it('takes a field out', () => {
    const held = part('<dc:creator>Me</dc:creator><dc:title>T</dc:title>');
    held.set({ creator: null });
    expect(held.read()).toEqual({ title: 'T' });
    expect(held.serialize()).toBe(
      `<cp:coreProperties ${NS}><dc:title>T</dc:title></cp:coreProperties>`,
    );
    // Taking out what is not there changes nothing, and asks for no
    // part to be written at all.
    const bare = part('');
    bare.set({ creator: null });
    expect(bare.isModified).toBe(false);
    expect(bare.serialize()).toBe(
      `<cp:coreProperties ${NS}></cp:coreProperties>`,
    );
    // Setting a field and taking it out again leaves the part as it was.
    bare.set({ creator: 'Me' });
    expect(bare.isModified).toBe(true);
    bare.set({ creator: null });
    expect(bare.isModified).toBe(false);
  });

  it('opens a part written as one tag to put something in it', () => {
    // `<cp:coreProperties/>` holds nothing and has no inside: a field
    // added to it has to open it rather than land before it.
    const held = CorePropertiesPart.parse(
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
        'xmlns:dc="http://purl.org/dc/elements/1.1/"/>',
    );
    held.set({ title: 'T', subject: 'S' });
    expect(held.serialize()).toBe(
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
        'xmlns:dc="http://purl.org/dc/elements/1.1/">' +
        '<dc:title>T</dc:title><dc:subject>S</dc:subject></cp:coreProperties>',
    );
  });

  it('changes nothing when one field of a patch is turned down', () => {
    const held = part('<dc:title>old</dc:title>');
    expect(() => held.set({ title: 'new', created: new Date('nope') })).toThrow(
      /created must be a valid Date/,
    );
    // The whole patch is read before anything is changed.
    expect(held.isModified).toBe(false);
    expect(held.read().title).toBe('old');
    expect(() => held.set({ title: 'new', creator: 'a\u0000b' })).toThrow(
      /U\+0000/,
    );
    expect(held.read().title).toBe('old');
  });

  it('keeps the comments written in a value, on the side they were on', () => {
    // The value is replaced whole, but a comment is not part of it: the
    // ones before the text stay before the new value and the rest after,
    // as a defined name's do. One outside the element stays where it is.
    const held = part(
      '<!-- before --><dc:title>a<!-- in here -->b</dc:title><!-- after -->',
    );
    expect(held.read().title).toBe('ab');
    held.set({ title: 'c' });
    expect(held.serialize()).toBe(
      `<cp:coreProperties ${NS}>` +
        '<!-- before --><dc:title>c<!-- in here --></dc:title>' +
        '<!-- after --></cp:coreProperties>',
    );
  });

  it('keeps a comment written before the value in front of the new one', () => {
    const held = part(
      '<dc:subject><!-- why -->old<!-- and --></dc:subject>' +
        '<dc:creator><!-- who --></dc:creator>',
    );
    held.set({ subject: 'new', creator: 'Me' });
    expect(held.serialize()).toBe(
      `<cp:coreProperties ${NS}>` +
        '<dc:subject><!-- why -->new<!-- and --></dc:subject>' +
        '<dc:creator><!-- who -->Me</dc:creator></cp:coreProperties>',
    );
  });

  it('takes the comments inside a field away with the field', () => {
    // There is nowhere for them to stay: they were written inside the
    // element being taken out.
    const held = part('<dc:title>a<!-- in here --></dc:title>');
    held.set({ title: null });
    expect(held.serialize()).toBe(
      `<cp:coreProperties ${NS}></cp:coreProperties>`,
    );
  });

  it('says so for a part it cannot read', () => {
    for (const text of ['<nope/>', 'not xml at all <']) {
      const held = CorePropertiesPart.parse(text);
      expect(held.editable).toBe(false);
      expect(held.read()).toEqual({});
      expect(held.isModified).toBe(false);
      expect(() => held.set({ creator: 'Me' })).toThrow(
        /docProps\/core\.xml cannot be read/,
      );
    }
  });

  it('refuses what it cannot write', () => {
    const held = part('');
    expect(() => held.set({ created: new Date('nope') })).toThrow(
      /created must be a valid Date/,
    );
    expect(() => held.set({ created: 'today' as never })).toThrow(
      /created must be a valid Date/,
    );
    expect(() => held.set({ creator: 42 as never })).toThrow(
      /creator must be text/,
    );
    expect(() => held.set({ creator: 'a\u0000b' })).toThrow(/U\+0000/);
    // Nothing was changed by a call that was turned down.
    expect(held.isModified).toBe(false);
  });

  it('changes nothing until it is told to', () => {
    const held = part('<dc:creator>Me</dc:creator>');
    expect(held.isModified).toBe(false);
    expect(held.isNew).toBe(false);
    held.set({ subject: undefined });
    expect(held.isModified).toBe(false);
    held.set({ subject: 'S' });
    expect(held.isModified).toBe(true);
    expect(CorePropertiesPart.create().isNew).toBe(true);
  });

  it('says nothing at all for bytes it could not read as text', () => {
    // The standard allows a part to be UTF-16; xcelljs does not read one
    // yet, and a file is not refused over it (see SpreadsheetDocument).
    const held = CorePropertiesPart.unreadable();
    expect(held.editable).toBe(false);
    expect(held.read()).toEqual({});
    expect(held.isModified).toBe(false);
    expect(() => held.set({ creator: 'Me' })).toThrow(/cannot be read/);
  });

  it('is made the way Excel writes one', () => {
    const held = CorePropertiesPart.create();
    held.set({ creator: 'Me' });
    expect(held.serialize()).toContain(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    );
    expect(held.serialize()).toContain('<dc:creator>Me</dc:creator>');
    expect(held.editable).toBe(true);
  });
});

const NS_APP =
  'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"';

function app(inside: string): ExtendedPropertiesPart {
  return ExtendedPropertiesPart.parse(
    `<Properties ${NS_APP}>${inside}</Properties>`,
  );
}

describe('the extended properties part', () => {
  it('reads the two fields it is after and leaves the rest alone', () => {
    const held = app(
      '<Application>Microsoft Excel</Application>' +
        '<Company>Acme</Company><Manager>Boss</Manager>' +
        '<AppVersion>16.0300</AppVersion>',
    );
    expect(held.read()).toEqual({ company: 'Acme', manager: 'Boss' });
    held.set({ company: 'Other' });
    const written = held.serialize();
    expect(written).toContain('<Company>Other</Company>');
    expect(written).toContain('<Manager>Boss</Manager>');
    // What the writing application said about itself is none of our
    // business, and the sheet list is the workbook's own.
    expect(written).toContain('<Application>Microsoft Excel</Application>');
    expect(written).toContain('<AppVersion>16.0300</AppVersion>');
  });

  it('says nothing for the empty element Excel writes', () => {
    // Excel writes `<Company></Company>` into every file it saves.
    expect(app('<Company></Company>').read()).toEqual({ company: '' });
  });

  it('fills an element that was written as one tag, attributes and all', () => {
    const held = app('<Company kept="yes"/>');
    held.set({ company: 'Acme' });
    expect(held.serialize()).toBe(
      `<Properties ${NS_APP}><Company kept="yes">Acme</Company></Properties>`,
    );
  });

  it('adds what the part does not hold, in the namespace of the part', () => {
    // openpyxl writes the two elements it cares about and no more.
    const held = app(
      '<Application>Microsoft Excel Compatible / Openpyxl 3.1.5</Application>' +
        '<AppVersion>3.1</AppVersion>',
    );
    held.set({ company: 'Acme', manager: 'Boss' });
    expect(held.serialize()).toContain(
      '<AppVersion>3.1</AppVersion><Company>Acme</Company>' +
        '<Manager>Boss</Manager></Properties>',
    );
  });

  it('writes the prefix the part is spelled with', () => {
    const held = ExtendedPropertiesPart.parse(
      '<ep:Properties xmlns:ep="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">' +
        '<ep:Company>Acme</ep:Company></ep:Properties>',
    );
    expect(held.read()).toEqual({ company: 'Acme' });
    held.set({ manager: 'Boss' });
    expect(held.serialize()).toContain('<ep:Manager>Boss</ep:Manager>');
  });

  it('opens a part written as one tag to put something in it', () => {
    const held = ExtendedPropertiesPart.parse(`<Properties ${NS_APP}/>`);
    held.set({ company: 'Acme' });
    expect(held.serialize()).toBe(
      `<Properties ${NS_APP}><Company>Acme</Company></Properties>`,
    );
  });

  it('takes a field out', () => {
    const held = app('<Company>Acme</Company><Manager>Boss</Manager>');
    held.set({ manager: null });
    expect(held.read()).toEqual({ company: 'Acme' });
    expect(held.serialize()).toBe(
      `<Properties ${NS_APP}><Company>Acme</Company></Properties>`,
    );
    // Taking out what the part does not hold asks nothing of it.
    const bare = app('<Company>Acme</Company>');
    bare.set({ manager: null });
    expect(bare.isModified).toBe(false);
  });

  it('refuses what it cannot write, changing nothing', () => {
    const held = app('<Company>Acme</Company>');
    expect(() => held.set({ company: 'a\u0000b' })).toThrow(/U\+0000/);
    expect(() => held.set({ manager: 42 as never })).toThrow(
      /manager must be text/,
    );
    expect(held.isModified).toBe(false);
    expect(held.read()).toEqual({ company: 'Acme' });
  });

  it('says so for a part it cannot read', () => {
    for (const held of [
      ExtendedPropertiesPart.parse('<nope/>'),
      ExtendedPropertiesPart.parse('not xml at all <'),
      ExtendedPropertiesPart.unreadable(),
    ]) {
      expect(held.editable).toBe(false);
      expect(held.read()).toEqual({});
      expect(held.isModified).toBe(false);
      expect(() => held.set({ company: 'Acme' })).toThrow(
        /docProps\/app\.xml cannot be read/,
      );
      // A patch that says nothing about this part asks nothing of it.
      held.set({ title: 'T' });
      expect(held.isModified).toBe(false);
    }
  });

  it('changes nothing until it is told to', () => {
    const held = app('<Company>Acme</Company>');
    expect([held.isModified, held.isNew, held.editable]).toEqual([
      false,
      false,
      true,
    ]);
    held.set({ company: undefined, title: 'T' });
    expect(held.isModified).toBe(false);
    held.set({ manager: 'Boss' });
    expect(held.isModified).toBe(true);
    const made = ExtendedPropertiesPart.create();
    expect([made.isNew, made.editable]).toEqual([true, true]);
    made.set({ company: 'Acme' });
    expect(made.serialize()).toBe(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        `<Properties ${NS_APP}><Company>Acme</Company></Properties>`,
    );
  });
});

describe('the sheet list in the extended properties part', () => {
  const VT =
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"';
  const pairs = (...groups: [string, number][]) =>
    `<HeadingPairs><vt:vector size="${groups.length * 2}" baseType="variant">` +
    groups
      .map(
        ([label, count]) =>
          `<vt:variant><vt:lpstr>${label}</vt:lpstr></vt:variant>` +
          `<vt:variant><vt:i4>${count}</vt:i4></vt:variant>`,
      )
      .join('') +
    '</vt:vector></HeadingPairs>';
  const titles = (...names: string[]) =>
    `<TitlesOfParts><vt:vector size="${names.length}" baseType="lpstr">` +
    names.map((name) => `<vt:lpstr>${name}</vt:lpstr>`).join('') +
    '</vt:vector></TitlesOfParts>';
  const listed = (inside: string) =>
    ExtendedPropertiesPart.parse(
      `<Properties ${NS_APP} ${VT}>${inside}</Properties>`,
    );

  it('writes the sheets where the file lists them, and nothing else', () => {
    const held = listed(
      pairs(['Named Ranges', 1], ['Worksheets', 2]) +
        titles('Rate', 'Report', 'Notes'),
    );
    held.setSheetTitles(['Report', 'Notes'], ['Report', 'Notes', 'Added']);
    expect(held.isModified).toBe(true);
    expect(held.serialize()).toContain(
      '<TitlesOfParts><vt:vector size="4" baseType="lpstr">' +
        '<vt:lpstr>Rate</vt:lpstr><vt:lpstr>Report</vt:lpstr>' +
        '<vt:lpstr>Notes</vt:lpstr><vt:lpstr>Added</vt:lpstr>' +
        '</vt:vector></TitlesOfParts>',
    );
    expect(held.serialize()).toContain(
      '<vt:variant><vt:i4>3</vt:i4></vt:variant></vt:vector></HeadingPairs>',
    );
  });

  it('leaves the list alone when it already says the sheets', () => {
    const held = listed(pairs(['Worksheets', 2]) + titles('Report', 'Notes'));
    held.setSheetTitles(['Report', 'Notes'], ['Report', 'Notes']);
    expect(held.isModified).toBe(false);
    // Told twice, the second word is the one that counts.
    held.setSheetTitles(['Report'], ['Report', 'Gone']);
    held.setSheetTitles(['Report', 'Notes'], ['Report', 'Notes']);
    expect(held.isModified).toBe(false);
  });

  it('keeps a comment written inside the count', () => {
    const held = listed(
      pairs(['Worksheets', 2]).replace('<vt:i4>2<', '<vt:i4><!--n-->2<') +
        titles('Report', 'Notes'),
    );
    held.setSheetTitles(['Report', 'Notes'], ['Report', 'Notes', 'Added']);
    expect(held.serialize()).toContain('<vt:i4><!--n-->3</vt:i4>');
  });

  it('knows the sheets by what a group holds, whatever it is called', () => {
    // Excel says "Worksheets"; another language's says it its own way,
    // and then the group holding the sheets the file came with is it.
    const held = listed(
      pairs(['정의된 이름', 1], ['워크시트', 2]) +
        titles('Rate', 'Report', 'Notes'),
    );
    held.setSheetTitles(['Report', 'Notes'], ['Report', 'Notes', 'Added']);
    expect(held.serialize()).toContain(
      '<vt:vector size="4" baseType="lpstr"><vt:lpstr>Rate</vt:lpstr>' +
        '<vt:lpstr>Report</vt:lpstr><vt:lpstr>Notes</vt:lpstr>' +
        '<vt:lpstr>Added</vt:lpstr></vt:vector>',
    );
    expect(held.serialize()).toContain(
      '<vt:variant><vt:i4>3</vt:i4></vt:variant></vt:vector></HeadingPairs>',
    );
  });

  it('leaves a list of other things alone', () => {
    // A file listing only its defined names: one group, and not the
    // sheets', however few of them there are.
    const held = listed(pairs(['Named Ranges', 1]) + titles('Rate'));
    held.setSheetTitles(['Report'], ['Report', 'Added']);
    expect(held.isModified).toBe(false);
  });

  it('spells a new name as the list is spelled, not as an entry is', () => {
    // An entry that declares its own prefix on itself: copying its name
    // onto a new entry would leave that prefix bound to nothing.
    const own =
      '<own:lpstr xmlns:own="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">Report</own:lpstr>';
    const held = listed(
      pairs(['Worksheets', 2]) +
        `<TitlesOfParts><vt:vector size="2" baseType="lpstr">${own}` +
        '<vt:lpstr>Notes</vt:lpstr></vt:vector></TitlesOfParts>',
    );
    held.setSheetTitles(['Report', 'Notes'], ['Report', 'Notes', 'Added']);
    const written = held.serialize();
    // The entry that was there keeps its own spelling and declaration.
    expect(written).toContain(own);
    expect(written).toContain('<vt:lpstr>Added</vt:lpstr>');
  });

  it('keeps what an entry that stays is written with', () => {
    const held = listed(
      pairs(['Worksheets', 2]) +
        '<TitlesOfParts><vt:vector size="2" baseType="lpstr">' +
        '<vt:lpstr xml:space="preserve"><!--keep-report-->Report</vt:lpstr>' +
        '<vt:lpstr/></vt:vector></TitlesOfParts>',
    );
    held.setSheetTitles(['Report', ''], ['Renamed', 'Notes', 'Added']);
    const written = held.serialize();
    expect(written).toContain(
      '<vt:lpstr xml:space="preserve"><!--keep-report-->Renamed</vt:lpstr>',
    );
    // One written as a single tag is opened to take its name.
    expect(written).toContain('<vt:lpstr>Notes</vt:lpstr>');
    expect(written).toContain('<vt:lpstr>Added</vt:lpstr>');
  });

  it('takes the entries a sheet left with it out of the list', () => {
    const held = listed(
      pairs(['Worksheets', 3], ['Named Ranges', 1]) +
        titles('Report', 'Notes', 'Spare', 'Rate'),
    );
    held.setSheetTitles(['Report', 'Notes', 'Spare'], ['Report', 'Notes']);
    expect(held.serialize()).toContain(
      '<vt:vector size="3" baseType="lpstr">' +
        '<vt:lpstr>Report</vt:lpstr><vt:lpstr>Notes</vt:lpstr>' +
        '<vt:lpstr>Rate</vt:lpstr></vt:vector>',
    );
    expect(held.serialize()).toContain('<vt:i4>2</vt:i4>');
  });

  it('leaves a list alone that was already stale', () => {
    // Two sheets, one of them listed: the file said that, and nothing
    // here changed the sheets.
    const held = listed(pairs(['Worksheets', 1]) + titles('Report'));
    held.setSheetTitles(['Report', 'Notes'], ['Report', 'Notes']);
    expect(held.isModified).toBe(false);
  });

  it('writes nothing where it cannot tell which the sheets are', () => {
    const left = [
      // No list at all (openpyxl writes none).
      '<Application>Openpyxl</Application>',
      // A list with no heading pairs beside it.
      titles('Report', 'Notes'),
      // Groups that do not add up to the entries there are.
      pairs(['Worksheets', 3]) + titles('Report', 'Notes'),
      // Several groups and none of them the sheets'.
      pairs(['Charts', 1], ['Named Ranges', 1]) + titles('Chart1', 'Rate'),
      // A pair that is not a label and a number.
      pairs(['Worksheets', 2]).replace('<vt:i4>2</vt:i4>', '<vt:r8>2</vt:r8>') +
        titles('Report', 'Notes'),
      // A count that is not a whole number.
      pairs(['Worksheets', 2]).replace('<vt:i4>2<', '<vt:i4>two<') +
        titles('Report', 'Notes'),
      // Half a pair.
      '<HeadingPairs><vt:vector size="1" baseType="variant">' +
        '<vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant>' +
        '</vt:vector></HeadingPairs>' +
        titles('Report', 'Notes'),
      // Something that is not a name in the list.
      pairs(['Worksheets', 2]) +
        titles('Report').replace(
          '</vt:vector>',
          '<vt:i4>2</vt:i4></vt:vector>',
        ),
      // A list written as one tag, with a group that says it is empty.
      pairs(['Worksheets', 0]) +
        '<TitlesOfParts><vt:vector size="0" baseType="lpstr"/></TitlesOfParts>',
    ];
    for (const inside of left) {
      const held = listed(inside);
      held.setSheetTitles(['Report', 'Notes'], ['Report', 'Notes', 'Added']);
      expect([inside.slice(0, 30), held.isModified]).toEqual([
        inside.slice(0, 30),
        false,
      ]);
    }
    // Nor one that could not be read at all.
    const unreadable = ExtendedPropertiesPart.unreadable();
    unreadable.setSheetTitles([], ['Report']);
    expect(unreadable.isModified).toBe(false);
  });

  it('names the first sheet of an empty list as the part spells names', () => {
    const held = listed(
      pairs(['Worksheets', 0]) +
        '<TitlesOfParts><vt:vector size="0" baseType="lpstr"></vt:vector>' +
        '</TitlesOfParts>',
    );
    held.setSheetTitles([], ['Report']);
    expect(held.serialize()).toContain(
      '<vt:vector size="1" baseType="lpstr"><vt:lpstr>Report</vt:lpstr>',
    );
  });

  it('writes a name as the list itself is spelled', () => {
    // A part that puts the list in the default namespace rather than
    // binding a prefix to it.
    const VTNS =
      'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"';
    const held = listed(
      pairs(['Worksheets', 0]) +
        `<TitlesOfParts><vector ${VTNS} size="0" baseType="lpstr"></vector>` +
        '</TitlesOfParts>',
    );
    held.setSheetTitles([], ['Report']);
    expect(held.serialize()).toContain('<lpstr>Report</lpstr>');
  });

  it('puts the first sheet where its group starts', () => {
    // A workbook whose list has a group before an empty sheet group.
    const held = listed(
      pairs(['Named Ranges', 1], ['Worksheets', 0]) + titles('Rate'),
    );
    held.setSheetTitles([], ['Report']);
    expect(held.serialize()).toContain(
      '<vt:vector size="2" baseType="lpstr">' +
        '<vt:lpstr>Rate</vt:lpstr><vt:lpstr>Report</vt:lpstr></vt:vector>',
    );
  });
});
