import JSZip from 'jszip';
import {
  DiagnosticIssue,
  MergeOptions,
  MergeReport,
  SelectedSlideRef,
  SlideDimensions,
} from './types';
import {
  NS,
  OoxmlRelationship,
  REL_TYPES,
  getZipFile,
  makeRelativeTarget,
  serializeRels,
} from './ooxml';
import { inspectDeck } from './inspector';
import { MediaStore } from './media';
import { ClonedMasterResult, ClonedSlideResult, GraphCloner } from './graphCloner';
import { resolveTargetDimensions } from './scaler';
import { buildContentTypesXml } from './contentTypes';
import { validatePptx } from './validator';

export interface DeckInput {
  id: string;
  fileName: string;
  buffer: ArrayBuffer | Uint8Array;
}

function buildPresentationXml(
  dims: SlideDimensions,
  slides: ClonedSlideResult[],
  masters: ClonedMasterResult[],
  notesMasters: ClonedMasterResult[],
  slideRelIds: string[],
  masterRelIds: string[],
  notesMasterRelIds: string[]
): string {
  const masterTags = masters
    .map((m, idx) => `    <p:sldMasterId id="${m.masterId}" r:id="${masterRelIds[idx]}"/>`)
    .join('\n');

  const notesMasterBlock =
    notesMasters.length > 0
      ? `  <p:notesMasterIdLst>\n${notesMasters
          .map((nm, idx) => `    <p:notesMasterId r:id="${notesMasterRelIds[idx]}"/>`)
          .join('\n')}\n  </p:notesMasterIdLst>\n`
      : '';

  const slideTags = slides
    .map((s, idx) => `    <p:sldId id="${s.sldId}" r:id="${slideRelIds[idx]}"/>`)
    .join('\n');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="${NS.DRAWING}" xmlns:r="${NS.OFFICE_REL}" xmlns:p="${NS.PRESENTATION}" saveSubsetFonts="1">
  <p:sldMasterIdLst>
${masterTags}
  </p:sldMasterIdLst>
${notesMasterBlock}  <p:sldIdLst>
${slideTags}
  </p:sldIdLst>
  <p:sldSz cx="${dims.cx}" cy="${dims.cy}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
  <p:defaultTextStyle>
    <a:defPPr><a:defRPr lang="en-US"/></a:defPPr>
  </p:defaultTextStyle>
</p:presentation>`;
}

function buildCorePropsXml(): string {
  const iso = new Date().toISOString();
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Merged Presentation</dc:title>
  <dc:creator>PPTX Forge</dc:creator>
  <dcterms:created xsi:type="dcterms:W3CDTF">${iso}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${iso}</dcterms:modified>
</cp:coreProperties>`;
}

function buildAppPropsXml(slideCount: number): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>PPTX Forge</Application>
  <Slides>${slideCount}</Slides>
</Properties>`;
}

function buildDefaultPresPropsXml(): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentationPr xmlns:a="${NS.DRAWING}" xmlns:r="${NS.OFFICE_REL}" xmlns:p="${NS.PRESENTATION}"/>`;
}

function buildDefaultViewPropsXml(): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:viewPr xmlns:a="${NS.DRAWING}" xmlns:r="${NS.OFFICE_REL}" xmlns:p="${NS.PRESENTATION}">
  <p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr>
  <p:slideViewPr><p:cSldViewPr><p:cViewPr varScale="1"><p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr></p:cSldViewPr></p:slideViewPr>
</p:viewPr>`;
}

function buildDefaultTableStylesXml(): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:tblStyleLst xmlns:a="${NS.DRAWING}" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`;
}

export async function mergeDecks(
  decks: DeckInput[],
  selectedSlides: SelectedSlideRef[],
  options: MergeOptions
): Promise<{ buffer: Uint8Array; report: MergeReport }> {
  if (selectedSlides.length === 0) {
    throw new Error('Select at least one slide to merge.');
  }

  const deckMap = new Map<string, { info: Awaited<ReturnType<typeof inspectDeck>>; zip: JSZip; index: number }>();
  const repairedIssues: DiagnosticIssue[] = [];

  for (let i = 0; i < decks.length; i++) {
    const d = decks[i];
    const info = await inspectDeck(d.id, d.fileName, d.buffer);
    const zip = await JSZip.loadAsync(d.buffer);
    deckMap.set(d.id, { info, zip, index: i });
    repairedIssues.push(...info.issues);
  }

  const firstDeckEntry = deckMap.get(selectedSlides[0].deckId);
  if (!firstDeckEntry) {
    throw new Error(`Unknown deckId "${selectedSlides[0].deckId}" in selectedSlides.`);
  }

  const targetDims = resolveTargetDimensions(options.aspectRatio, firstDeckEntry.info.dimensions);
  const mediaStore = new MediaStore();
  const cloner = new GraphCloner(
    mediaStore,
    targetDims,
    options.masterMode,
    options.fontMappings,
    options.dedupeMedia,
    options.mediaOverrides || {},
    options.webpToPng,
    options.apiOrigin
  );

  const clonedSlides: ClonedSlideResult[] = [];
  let scaledSlidesCount = 0;

  for (const ref of selectedSlides) {
    const entry = deckMap.get(ref.deckId);
    if (!entry) {
      throw new Error(`Unknown deckId "${ref.deckId}" in selectedSlides.`);
    }
    const slideInfo = entry.info.slides[ref.slideIndex];
    if (!slideInfo) {
      throw new Error(`Slide index ${ref.slideIndex} out of bounds for deck "${entry.info.fileName}".`);
    }

    const cloned = await cloner.cloneSlide(
      ref.deckId,
      entry.index,
      entry.zip,
      slideInfo.partPath,
      entry.info.dimensions
    );

    if (cloned.scaled) {
      scaledSlidesCount++;
      repairedIssues.push({
        severity: 'fixed',
        code: 'ASPECT_RATIO_MISMATCH',
        message: `Scaled slide from ${entry.info.dimensions.label} to ${targetDims.label}.`,
        slideNumber: clonedSlides.length + 1,
      });
    }

    clonedSlides.push(cloned);
  }

  cloner.finalizeHyperlinks();
  repairedIssues.push(...cloner.issues);

  const clonedMasters = cloner.getClonedMasters();
  const clonedNotesMasters = cloner.getClonedNotesMasters();
  const archiveEntries = new Map<string, string | Uint8Array>();

  for (const [path, content] of cloner.getOutputFiles().entries()) {
    archiveEntries.set(path, content);
  }
  for (const [path, bytes] of mediaStore.entries()) {
    archiveEntries.set(path, bytes);
  }

  const presRels: OoxmlRelationship[] = [];
  let rIdCounter = 1;

  const masterRelIds: string[] = [];
  for (const m of clonedMasters) {
    const rId = `rId${rIdCounter++}`;
    masterRelIds.push(rId);
    presRels.push({
      id: rId,
      type: REL_TYPES.SLIDE_MASTER,
      target: makeRelativeTarget('ppt/presentation.xml', m.masterPath),
      targetMode: 'Internal',
    });
  }

  const notesMasterRelIds: string[] = [];
  for (const nm of clonedNotesMasters) {
    const rId = `rId${rIdCounter++}`;
    notesMasterRelIds.push(rId);
    presRels.push({
      id: rId,
      type: REL_TYPES.NOTES_MASTER,
      target: makeRelativeTarget('ppt/presentation.xml', nm.masterPath),
      targetMode: 'Internal',
    });
  }

  const slideRelIds: string[] = [];
  for (const s of clonedSlides) {
    const rId = `rId${rIdCounter++}`;
    slideRelIds.push(rId);
    presRels.push({
      id: rId,
      type: REL_TYPES.SLIDE,
      target: makeRelativeTarget('ppt/presentation.xml', s.slidePath),
      targetMode: 'Internal',
    });
  }

  const presPropsFile = getZipFile(firstDeckEntry.zip, 'ppt/presProps.xml');
  archiveEntries.set(
    'ppt/presProps.xml',
    presPropsFile ? await presPropsFile.async('string') : buildDefaultPresPropsXml()
  );
  presRels.push({
    id: `rId${rIdCounter++}`,
    type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps',
    target: 'presProps.xml',
    targetMode: 'Internal',
  });

  const viewPropsFile = getZipFile(firstDeckEntry.zip, 'ppt/viewProps.xml');
  archiveEntries.set(
    'ppt/viewProps.xml',
    viewPropsFile ? await viewPropsFile.async('string') : buildDefaultViewPropsXml()
  );
  presRels.push({
    id: `rId${rIdCounter++}`,
    type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps',
    target: 'viewProps.xml',
    targetMode: 'Internal',
  });

  const tableStylesFile = getZipFile(firstDeckEntry.zip, 'ppt/tableStyles.xml');
  archiveEntries.set(
    'ppt/tableStyles.xml',
    tableStylesFile ? await tableStylesFile.async('string') : buildDefaultTableStylesXml()
  );
  presRels.push({
    id: `rId${rIdCounter++}`,
    type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles',
    target: 'tableStyles.xml',
    targetMode: 'Internal',
  });

  archiveEntries.set(
    'ppt/presentation.xml',
    buildPresentationXml(
      targetDims,
      clonedSlides,
      clonedMasters,
      clonedNotesMasters,
      slideRelIds,
      masterRelIds,
      notesMasterRelIds
    )
  );
  archiveEntries.set('ppt/_rels/presentation.xml.rels', serializeRels(presRels));

  archiveEntries.set(
    '_rels/.rels',
    serializeRels([
      {
        id: 'rId1',
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
        target: 'ppt/presentation.xml',
        targetMode: 'Internal',
      },
      {
        id: 'rId2',
        type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
        target: 'docProps/core.xml',
        targetMode: 'Internal',
      },
      {
        id: 'rId3',
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties',
        target: 'docProps/app.xml',
        targetMode: 'Internal',
      },
    ])
  );
  archiveEntries.set('docProps/core.xml', buildCorePropsXml());
  archiveEntries.set('docProps/app.xml', buildAppPropsXml(clonedSlides.length));
  archiveEntries.set('[Content_Types].xml', buildContentTypesXml(archiveEntries));

  const outZip = new JSZip();
  for (const [path, data] of archiveEntries.entries()) {
    outZip.file(path, data);
  }

  const buffer = await outZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  const validation = await validatePptx(buffer);

  return {
    buffer,
    report: {
      totalSlides: clonedSlides.length,
      outputDimensions: targetDims,
      scaledSlidesCount,
      dedupedMediaCount: mediaStore.dedupedCount,
      savedBytes: mediaStore.savedBytes,
      transcodedWebpCount: mediaStore.transcodedWebpCount,
      repairedIssues,
      validationErrors: validation.errors,
    },
  };
}

