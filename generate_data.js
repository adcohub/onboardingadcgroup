const XLSX = require('xlsx');
const xml2js = require('xml2js');
const fs = require('fs');
const path = require('path');

const parser = new xml2js.Parser();

// Mapeamento de links para cada planilha
const sheetLinksMap = {
  1: { // Back Office - sheet1.xml.rels
    'rId1': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/62e84840-6c9f-49dc-8ee8-0b1104c33624', // Video 1
    'rId2': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/7bf059ea-2e85-404f-831d-0a73caf3cf21', // Flashcards 1
    'rId5': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/7492a53c-0667-4796-ab59-5518426d7d2e', // Quiz 1
    'rId6': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/bfe726e0-474a-44d5-8b54-2eb4640f5590', // Video 2
    'rId7': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/72ef128d-d05c-4ad9-aab9-83b0eff8df65', // Video 3 (policies)
    'rId9': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/960e6cae-a433-417f-9bf2-3d6d78ecc5bf', // Flashcards 2
    'rId10': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/0f16cdee-3f7b-488f-bba4-d549bcc8bc99', // Quiz 2
    'rId11': 'https://notebooklm.google.com/notebook/8ac81c22-47f1-49b0-987c-717926efbbcd/artifact/41f1daab-f014-47b0-b433-d54ca56c29f8', // Video 4 (Training Orisdent)
    'rId13': 'https://notebooklm.google.com/notebook/8ac81c22-47f1-49b0-987c-717926efbbcd/artifact/c20266cc-9a97-42e4-a09b-9737a7129af1', // Flashcards 3 (Orisdent)
    'rId14': 'https://notebooklm.google.com/notebook/8ac81c22-47f1-49b0-987c-717926efbbcd/artifact/599621d2-aa30-4b84-bc0f-03aa00dc90a5', // Quiz 3 (Orisdent)
    'rId18': 'https://notebooklm.google.com/notebook/37e29ff4-625b-483d-8c04-3745ef9b09a2/artifact/2321f82d-07c2-4092-937c-988bb2f69954', // Video dentale
    'rId19': 'https://app.read.ai/analytics/meetings/01KPQKTGCBMB45475B6AFR9DW4', // Chat/viaggio dentista
    'rId4': 'https://drive.google.com/drive/folders/1F2Uyvj5KHyD6ULa-RFFWQxdd-7EdQc84?usp=drive_link' // Back Office folder
  },
  2: { // Centralino - sheet2.xml.rels
    'rId1': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/62e84840-6c9f-49dc-8ee8-0b1104c33624',
    'rId2': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/7bf059ea-2e85-404f-831d-0a73caf3cf21',
    'rId5': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/7492a53c-0667-4796-ab59-5518426d7d2e',
    'rId6': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/bfe726e0-474a-44d5-8b54-2eb4640f5590',
    'rId7': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/72ef128d-d05c-4ad9-aab9-83b0eff8df65',
    'rId9': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/960e6cae-a433-417f-9bf2-3d6d78ecc5bf',
    'rId10': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/0f16cdee-3f7b-488f-bba4-d549bcc8bc99',
    'rId11': 'https://notebooklm.google.com/notebook/e57e0175-80d5-46c7-bc49-90f539437c12/artifact/7f194e4d-49f3-4cf6-ad9a-a767f9ac1124', // Video mansionario centralino
    'rId13': 'https://notebooklm.google.com/notebook/e57e0175-80d5-46c7-bc49-90f539437c12/artifact/67593dc1-935d-4086-926a-5c2d5048db49', // Flashcards centralino
    'rId14': 'https://notebooklm.google.com/notebook/e57e0175-80d5-46c7-bc49-90f539437c12/artifact/e4064108-d4f9-41a6-86ff-6739b5670dcd', // Quiz centralino
    'rId18': 'https://notebooklm.google.com/notebook/37e29ff4-625b-483d-8c04-3745ef9b09a2/artifact/2321f82d-07c2-4092-937c-988bb2f69954',
    'rId19': 'https://app.read.ai/analytics/meetings/01KPQKTGCBMB45475B6AFR9DW4',
    'rId4': 'https://drive.google.com/drive/folders/1zvWzEG9aZQJYvxgm2pNhU8A-i9Ejah3S?usp=sharing' // Centralino folder
  },
  3: { // Check In - sheet3.xml.rels
    'rId1': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/62e84840-6c9f-49dc-8ee8-0b1104c33624',
    'rId2': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/7bf059ea-2e85-404f-831d-0a73caf3cf21',
    'rId5': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/7492a53c-0667-4796-ab59-5518426d7d2e',
    'rId6': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/bfe726e0-474a-44d5-8b54-2eb4640f5590',
    'rId7': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/72ef128d-d05c-4ad9-aab9-83b0eff8df65',
    'rId9': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/960e6cae-a433-417f-9bf2-3d6d78ecc5bf',
    'rId10': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/0f16cdee-3f7b-488f-bba4-d549bcc8bc99',
    'rId11': 'https://notebooklm.google.com/notebook/52d59bcb-5a66-46cb-8216-5945fa7d56e3/artifact/63dea700-691c-4f5b-b5de-43acddf4027b', // Video check in
    'rId13': 'https://notebooklm.google.com/notebook/52d59bcb-5a66-46cb-8216-5945fa7d56e3/artifact/3c6e8dcc-0a1b-444b-83e3-e4b9794cd31a', // Flashcards check in
    'rId14': 'https://notebooklm.google.com/notebook/52d59bcb-5a66-46cb-8216-5945fa7d56e3/artifact/40bc4952-6c3a-450e-8e8b-2354184fe216', // Quiz check in
    'rId18': 'https://notebooklm.google.com/notebook/37e29ff4-625b-483d-8c04-3745ef9b09a2/artifact/2321f82d-07c2-4092-937c-988bb2f69954',
    'rId19': 'https://app.read.ai/analytics/meetings/01KPQKTGCBMB45475B6AFR9DW4',
    'rId4': 'https://drive.google.com/drive/folders/1C92d4noGXFBwDEWxTWOdbnMoEQ6-_HRs?usp=sharing' // Check In folder
  },
  4: { // Check Out - sheet4.xml.rels
    'rId1': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/62e84840-6c9f-49dc-8ee8-0b1104c33624',
    'rId2': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/7bf059ea-2e85-404f-831d-0a73caf3cf21',
    'rId5': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/7492a53c-0667-4796-ab59-5518426d7d2e',
    'rId6': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/bfe726e0-474a-44d5-8b54-2eb4640f5590',
    'rId7': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/72ef128d-d05c-4ad9-aab9-83b0eff8df65',
    'rId9': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/960e6cae-a433-417f-9bf2-3d6d78ecc5bf',
    'rId10': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/0f16cdee-3f7b-488f-bba4-d549bcc8bc99',
    'rId11': 'https://notebooklm.google.com/notebook/52d59bcb-5a66-46cb-8216-5945fa7d56e3/artifact/51c9b4a7-761d-4365-a506-b54e39f6c224', // Video check out
    'rId13': 'https://notebooklm.google.com/notebook/52d59bcb-5a66-46cb-8216-5945fa7d56e3/artifact/0ba1cc31-f0bf-4397-9518-b94c88cbb1ad', // Flashcards check out
    'rId14': 'https://notebooklm.google.com/notebook/52d59bcb-5a66-46cb-8216-5945fa7d56e3/artifact/00a4666d-82fa-4093-8b72-d7b77e2b7363', // Quiz check out
    'rId25': 'https://notebooklm.google.com/notebook/cfcccf15-5c9a-4672-bd56-0dbb5aba6824/artifact/cea23f85-048b-452f-b1ac-c3abf4de93fa', // Flashcards assicurazioni
    'rId18': 'https://notebooklm.google.com/notebook/37e29ff4-625b-483d-8c04-3745ef9b09a2/artifact/2321f82d-07c2-4092-937c-988bb2f69954',
    'rId19': 'https://app.read.ai/analytics/meetings/01KPQKTGCBMB45475B6AFR9DW4',
    'rId4': 'https://drive.google.com/drive/folders/14fL3pOITHAtrgDiH9C9Hf2CRB2hB3CVu?usp=sharing' // Check Out folder
  },
  5: { // Finance - sheet5.xml.rels
    'rId1': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/62e84840-6c9f-49dc-8ee8-0b1104c33624',
    'rId2': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/7bf059ea-2e85-404f-831d-0a73caf3cf21',
    'rId5': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/7492a53c-0667-4796-ab59-5518426d7d2e',
    'rId6': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/bfe726e0-474a-44d5-8b54-2eb4640f5590',
    'rId7': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/72ef128d-d05c-4ad9-aab9-83b0eff8df65',
    'rId9': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/960e6cae-a433-417f-9bf2-3d6d78ecc5bf',
    'rId10': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/0f16cdee-3f7b-488f-bba4-d549bcc8bc99',
    'rId11': 'https://notebooklm.google.com/notebook/280a5be3-7ae9-4b61-b27e-47c4260d1d62/artifact/2440e680-6e99-4da8-82d6-40f6b2ac00e7', // Video finance
    'rId13': 'https://notebooklm.google.com/notebook/280a5be3-7ae9-4b61-b27e-47c4260d1d62/artifact/52730548-bf59-4ef5-8b2a-2b5436000ac1', // Flashcards finance
    'rId14': 'https://notebooklm.google.com/notebook/280a5be3-7ae9-4b61-b27e-47c4260d1d62/artifact/e6632597-d8d6-4160-9a14-b6b00231b2ea', // Quiz finance
    'rId18': 'https://notebooklm.google.com/notebook/37e29ff4-625b-483d-8c04-3745ef9b09a2/artifact/2321f82d-07c2-4092-937c-988bb2f69954',
    'rId19': 'https://app.read.ai/analytics/meetings/01KPQKTGCBMB45475B6AFR9DW4',
    'rId4': 'https://drive.google.com/drive/folders/14fL3pOITHAtrgDiH9C9Hf2CRB2hB3CVu?usp=sharing' // Finance folder
  }
};

// Estrutura com todos os módulos para cada role
const coursesStructure = {
  'Back Office': {
    folder: sheetLinksMap[1]['rId4'],
    modules: [
      { title: 'Benvenuto + presentazione ADC Group', video: sheetLinksMap[1]['rId1'], flashcards: sheetLinksMap[1]['rId2'], quiz: sheetLinksMap[1]['rId5'] },
      { title: 'Causatività ed Eccellenza + Policies e valore', video: sheetLinksMap[1]['rId6'], flashcards: sheetLinksMap[1]['rId9'], quiz: sheetLinksMap[1]['rId10'] },
      { title: 'Mansionario Back Office', video: '', flashcards: '', quiz: '' },
      { title: 'Training base Orisdent', video: sheetLinksMap[1]['rId11'], flashcards: sheetLinksMap[1]['rId13'], quiz: sheetLinksMap[1]['rId14'] },
      { title: 'Training dentale', video: sheetLinksMap[1]['rId18'], flashcards: '', quiz: '' },
      { title: 'Viaggio del dentista', video: '', flashcards: '', quiz: '' },
      { title: 'Assicurazioni', video: '', flashcards: '', quiz: '' }
    ]
  },
  'Centralino': {
    folder: sheetLinksMap[2]['rId4'],
    modules: [
      { title: 'Benvenuto + presentazione ADC Group', video: sheetLinksMap[2]['rId1'], flashcards: sheetLinksMap[2]['rId2'], quiz: sheetLinksMap[2]['rId5'] },
      { title: 'Causatività ed Eccellenza + Policies e valore', video: sheetLinksMap[2]['rId6'], flashcards: sheetLinksMap[2]['rId9'], quiz: sheetLinksMap[2]['rId10'] },
      { title: 'Mansionario Centralino', video: sheetLinksMap[2]['rId11'], flashcards: sheetLinksMap[2]['rId13'], quiz: sheetLinksMap[2]['rId14'] },
      { title: 'Training base Orisdent', video: '', flashcards: '', quiz: '' },
      { title: 'Training dentale', video: sheetLinksMap[2]['rId18'], flashcards: '', quiz: '' },
      { title: 'Viaggio del dentista', video: '', flashcards: '', quiz: '' },
      { title: 'Assicurazioni', video: '', flashcards: '', quiz: '' }
    ]
  },
  'Check In': {
    folder: sheetLinksMap[3]['rId4'],
    modules: [
      { title: 'Benvenuto + presentazione ADC Group', video: sheetLinksMap[3]['rId1'], flashcards: sheetLinksMap[3]['rId2'], quiz: sheetLinksMap[3]['rId5'] },
      { title: 'Causatività ed Eccellenza + Policies e valore', video: sheetLinksMap[3]['rId6'], flashcards: sheetLinksMap[3]['rId9'], quiz: sheetLinksMap[3]['rId10'] },
      { title: 'Mansionario Check In', video: sheetLinksMap[3]['rId11'], flashcards: sheetLinksMap[3]['rId13'], quiz: sheetLinksMap[3]['rId14'] },
      { title: 'Training base Orisdent', video: '', flashcards: '', quiz: '' },
      { title: 'Training dentale', video: sheetLinksMap[3]['rId18'], flashcards: '', quiz: '' },
      { title: 'Viaggio del dentista', video: '', flashcards: '', quiz: '' },
      { title: 'Assicurazioni', video: '', flashcards: '', quiz: '' }
    ]
  },
  'Check Out': {
    folder: sheetLinksMap[4]['rId4'],
    modules: [
      { title: 'Benvenuto + presentazione ADC Group', video: sheetLinksMap[4]['rId1'], flashcards: sheetLinksMap[4]['rId2'], quiz: sheetLinksMap[4]['rId5'] },
      { title: 'Causatività ed Eccellenza + Policies e valore', video: sheetLinksMap[4]['rId6'], flashcards: sheetLinksMap[4]['rId9'], quiz: sheetLinksMap[4]['rId10'] },
      { title: 'Mansionario Check Out', video: sheetLinksMap[4]['rId11'], flashcards: sheetLinksMap[4]['rId13'], quiz: sheetLinksMap[4]['rId14'] },
      { title: 'Training base Orisdent', video: '', flashcards: '', quiz: '' },
      { title: 'Training dentale', video: sheetLinksMap[4]['rId18'], flashcards: '', quiz: '' },
      { title: 'Viaggio del dentista', video: '', flashcards: '', quiz: '' },
      { title: 'Assicurazioni', video: '', flashcards: sheetLinksMap[4]['rId25'], quiz: '' }
    ]
  },
  'Finance//Contabilità': {
    folder: sheetLinksMap[5]['rId4'],
    modules: [
      { title: 'Benvenuto + presentazione ADC Group', video: sheetLinksMap[5]['rId1'], flashcards: sheetLinksMap[5]['rId2'], quiz: sheetLinksMap[5]['rId5'] },
      { title: 'Causatività ed Eccellenza + Policies e valore', video: sheetLinksMap[5]['rId6'], flashcards: sheetLinksMap[5]['rId9'], quiz: sheetLinksMap[5]['rId10'] },
      { title: 'Mansionario Finance', video: sheetLinksMap[5]['rId11'], flashcards: sheetLinksMap[5]['rId13'], quiz: sheetLinksMap[5]['rId14'] },
      { title: 'Training base Orisdent', video: '', flashcards: '', quiz: '' },
      { title: 'Training dentale', video: sheetLinksMap[5]['rId18'], flashcards: '', quiz: '' },
      { title: 'Viaggio del dentista', video: '', flashcards: '', quiz: '' },
      { title: 'Assicurazioni', video: '', flashcards: '', quiz: '' }
    ]
  }
};

// Gerar data.js com todos os dados
const rolesArray = Object.keys(coursesStructure).map(roleName => ({
  name: roleName,
  uploadForm: coursesStructure[roleName].folder,
  modules: coursesStructure[roleName].modules
}));

const jsContent = `const roles = ${JSON.stringify(rolesArray, null, 2)};`;

fs.writeFileSync(path.join(__dirname, 'data.js'), jsContent);
console.log('✅ data.js criado com SUCESSO!');
console.log('\n📊 Resumo:');
console.log(`Roles: ${Object.keys(coursesStructure).join(', ')}`);
console.log(`Total de módulos por role: ${coursesStructure['Back Office'].modules.length}`);
