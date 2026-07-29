const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

// Todos os links mapeados de forma precisa
const links = {
  // Back Office
  'backoffice_video_benvenuto': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/62e84840-6c9f-49dc-8ee8-0b1104c33624',
  'backoffice_flashcards_adcgroup': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/7bf059ea-2e85-404f-831d-0a73caf3cf21',
  'backoffice_quiz1': 'https://notebooklm.google.com/notebook/dc2758d8-3a14-48e2-992f-da1bd17f5faf/artifact/7492a53c-0667-4796-ab59-5518426d7d2e',
  
  'backoffice_video_causativity': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/bfe726e0-474a-44d5-8b54-2eb4640f5590',
  'backoffice_video_policies': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/72ef128d-d05c-4ad9-aab9-83b0eff8df65',
  'backoffice_flashcards_causpol': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/960e6cae-a433-417f-9bf2-3d6d78ecc5bf',
  'backoffice_quiz2': 'https://notebooklm.google.com/notebook/16b9513a-3e6d-4ec9-8400-3bd6516d3fbf/artifact/0f16cdee-3f7b-488f-bba4-d549bcc8bc99',
  
  'backoffice_video_mansionario': 'https://notebooklm.google.com/notebook/8ac81c22-47f1-49b0-987c-717926efbbcd/artifact/41f1daab-f014-47b0-b433-d54ca56c29f8', // Mesmo video para mansionarios inicialmente
  'backoffice_flashcards_mansionario': 'https://notebooklm.google.com/notebook/8ac81c22-47f1-49b0-987c-717926efbbcd/artifact/c20266cc-9a97-42e4-a09b-9737a7129af1',
  'backoffice_quiz3': 'https://notebooklm.google.com/notebook/8ac81c22-47f1-49b0-987c-717926efbbcd/artifact/599621d2-aa30-4b84-bc0f-03aa00dc90a5',
  
  'backoffice_video_orisdent': 'https://notebooklm.google.com/notebook/8ac81c22-47f1-49b0-987c-717926efbbcd/artifact/41f1daab-f014-47b0-b433-d54ca56c29f8',
  'backoffice_flashcards_orisdent': 'https://notebooklm.google.com/notebook/8ac81c22-47f1-49b0-987c-717926efbbcd/artifact/c20266cc-9a97-42e4-a09b-9737a7129af1',
  'backoffice_quiz4': 'https://notebooklm.google.com/notebook/8ac81c22-47f1-49b0-987c-717926efbbcd/artifact/599621d2-aa30-4b84-bc0f-03aa00dc90a5',
  
  'backoffice_video_dentale': 'https://notebooklm.google.com/notebook/37e29ff4-625b-483d-8c04-3745ef9b09a2/artifact/2321f82d-07c2-4092-937c-988bb2f69954',
  'backoffice_quiz5': 'https://notebooklm.google.com/notebook/52d59bcb-5a66-46cb-8216-5945fa7d56e3/artifact/7305188c-9a76-4d73-855e-e3b72f7a3100',
  'backoffice_training_viaggio': 'https://notebooklm.google.com/notebook/37e29ff4-625b-483d-8c04-3745ef9b09a2/artifact/2321f82d-07c2-4092-937c-988bb2f69954',
  'backoffice_flashcards_viaggio': 'https://notebooklm.google.com/notebook/52d59bcb-5a66-46cb-8216-5945fa7d56e3/artifact/579c81b2-d860-4b89-95c8-c8d863500d1e',
  'backoffice_quiz6': 'https://notebooklm.google.com/notebook/52d59bcb-5a66-46cb-8216-5945fa7d56e3/artifact/579c81b2-d860-4b89-95c8-c8d863500d1e',
  
  'backoffice_video_assicurazioni': 'https://notebooklm.google.com/notebook/cfcccf15-5c9a-4672-bd56-0dbb5aba6824/artifact/1bbe069a-aedc-48e3-9355-f68682b23033',
  'backoffice_flashcards_assicurazioni': 'https://notebooklm.google.com/notebook/cfcccf15-5c9a-4672-bd56-0dbb5aba6824/artifact/288ec5ba-744f-4ade-b4d6-82fe06ea8212',
  'backoffice_quiz7': 'https://notebooklm.google.com/notebook/cfcccf15-5c9a-4672-bd56-0dbb5aba6824/artifact/b846e511-cb2d-4a05-b7c7-e2b74cf3a383',
  
  'chat_ai': 'https://app.read.ai/analytics/meetings/01KPQKTGCBMB45475B6AFR9DW4',
  'luca_pellegrini': 'https://drive.google.com/file/d/19oIZB3qtOe-u7B319FORHiE9eksMw-xB/view',
  
  // Centralino
  'centralino_video_mansionario': 'https://notebooklm.google.com/notebook/e57e0175-80d5-46c7-bc49-90f539437c12/artifact/7f194e4d-49f3-4cf6-ad9a-a767f9ac1124',
  'centralino_flashcards_mansionario': 'https://notebooklm.google.com/notebook/e57e0175-80d5-46c7-bc49-90f539437c12/artifact/67593dc1-935d-4086-926a-5c2d5048db49',
  'centralino_quiz3': 'https://notebooklm.google.com/notebook/e57e0175-80d5-46c7-bc49-90f539437c12/artifact/e4064108-d4f9-41a6-86ff-6739b5670dcd',
  
  // Check In
  'checkin_video_mansionario': 'https://notebooklm.google.com/notebook/52d59bcb-5a66-46cb-8216-5945fa7d56e3/artifact/63dea700-691c-4f5b-b5de-43acddf4027b',
  'checkin_flashcards_mansionario': 'https://notebooklm.google.com/notebook/52d59bcb-5a66-46cb-8216-5945fa7d56e3/artifact/3c6e8dcc-0a1b-444b-83e3-e4b9794cd31a',
  'checkin_quiz3': 'https://notebooklm.google.com/notebook/52d59bcb-5a66-46cb-8216-5945fa7d56e3/artifact/40bc4952-6c3a-450e-8e8b-2354184fe216',
  
  // Check Out
  'checkout_video_mansionario': 'https://notebooklm.google.com/notebook/52d59bcb-5a66-46cb-8216-5945fa7d56e3/artifact/51c9b4a7-761d-4365-a506-b54e39f6c224',
  'checkout_flashcards_mansionario': 'https://notebooklm.google.com/notebook/52d59bcb-5a66-46cb-8216-5945fa7d56e3/artifact/0ba1cc31-f0bf-4397-9518-b94c88cbb1ad',
  'checkout_quiz3': 'https://notebooklm.google.com/notebook/52d59bcb-5a66-46cb-8216-5945fa7d56e3/artifact/00a4666d-82fa-4093-8b72-d7b77e2b7363',
  
  // Finance
  'finance_video_mansionario': 'https://notebooklm.google.com/notebook/280a5be3-7ae9-4b61-b27e-47c4260d1d62/artifact/2440e680-6e99-4da8-82d6-40f6b2ac00e7',
  'finance_flashcards_mansionario': 'https://notebooklm.google.com/notebook/280a5be3-7ae9-4b61-b27e-47c4260d1d62/artifact/52730548-bf59-4ef5-8b2a-2b5436000ac1',
  'finance_quiz3': 'https://notebooklm.google.com/notebook/280a5be3-7ae9-4b61-b27e-47c4260d1d62/artifact/e6632597-d8d6-4160-9a14-b6b00231b2ea',
  
  // Drive folders
  'backoffice_folder': 'https://drive.google.com/drive/folders/1F2Uyvj5KHyD6ULa-RFFWQxdd-7EdQc84?usp=drive_link',
  'centralino_folder': 'https://drive.google.com/drive/folders/1zvWzEG9aZQJYvxgm2pNhU8A-i9Ejah3S?usp=sharing',
  'checkin_folder': 'https://drive.google.com/drive/folders/1C92d4noGXFBwDEWxTWOdbnMoEQ6-_HRs?usp=sharing',
  'checkout_folder': 'https://drive.google.com/drive/folders/14fL3pOITHAtrgDiH9C9Hf2CRB2hB3CVu?usp=sharing',
  'finance_folder': 'https://drive.google.com/drive/folders/14fL3pOITHAtrgDiH9C9Hf2CRB2hB3CVu?usp=sharing'
};

// Estrutura com TODOS os módulos e itens conforme solicitado
const roles = [
  {
    name: 'Back Office',
    uploadForm: links['backoffice_folder'],
    modules: [
      {
        title: 'Benvenuto + Presentazione ADC Group',
        items: [
          { name: 'Video - Benvenuto + presentazione ADC Group', link: links['backoffice_video_benvenuto'], type: 'video' },
          { name: 'Flashcards - ADC group', link: links['backoffice_flashcards_adcgroup'], type: 'flashcards' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Quiz 1 - ADC Group', link: links['backoffice_quiz1'], type: 'quiz' }
        ]
      },
      {
        title: 'Causatività ed Eccellenza + Policies',
        items: [
          { name: 'Video - Causatività ed Eccellenza', link: links['backoffice_video_causativity'], type: 'video' },
          { name: 'Video - Policies e valore', link: links['backoffice_video_policies'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Flashcards - Causatività ed Eccellenza + Policies e valore', link: links['backoffice_flashcards_causpol'], type: 'flashcards' },
          { name: 'Quiz 2 - Causatività ed Eccellenza + Policies e valore', link: links['backoffice_quiz2'], type: 'quiz' }
        ]
      },
      {
        title: 'Mansionario Back Office',
        items: [
          { name: 'Video - Prima parte Mansionario - Back Office', link: links['backoffice_video_mansionario'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Flashcards - Mansionario parte uno - Back Office', link: links['backoffice_flashcards_mansionario'], type: 'flashcards' },
          { name: 'Quiz 3 - Mansionario parte uno - Back Office', link: links['backoffice_quiz3'], type: 'quiz' }
        ]
      },
      {
        title: 'Training Base Orisdent',
        items: [
          { name: 'Training base Orisdent', link: links['backoffice_video_orisdent'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Flashcards - Orisdent', link: links['backoffice_flashcards_orisdent'], type: 'flashcards' },
          { name: 'Quiz 4 - Orisdent', link: links['backoffice_quiz4'], type: 'quiz' },
          { name: 'Formazione Orisdent con LUCA PELLEGRINI', link: links['luca_pellegrini'], type: 'document' }
        ]
      },
      {
        title: 'Training Dentale',
        items: [
          { name: 'Training dentale', link: links['backoffice_video_dentale'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Quiz 5', link: links['backoffice_quiz5'], type: 'quiz' },
          { name: 'Training - Viaggio del dentista', link: links['backoffice_training_viaggio'], type: 'video' },
          { name: 'Flashcards', link: links['backoffice_flashcards_viaggio'], type: 'flashcards' },
          { name: 'Quiz 6', link: links['backoffice_quiz6'], type: 'quiz' }
        ]
      },
      {
        title: 'Assicurazioni',
        items: [
          { name: 'Operational Check In Check Out Flow', link: '', type: 'text' },
          { name: 'Gestire le Assicurazioni', link: '', type: 'text' },
          { name: 'Video assicurazione', link: links['backoffice_video_assicurazioni'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Convenzioni - Flashcards', link: links['backoffice_flashcards_assicurazioni'], type: 'flashcards' },
          { name: 'Quiz 7 - Assicurazioni', link: links['backoffice_quiz7'], type: 'quiz' }
        ]
      }
    ]
  },
  {
    name: 'Centralino',
    uploadForm: links['centralino_folder'],
    modules: [
      {
        title: 'Benvenuto + Presentazione ADC Group',
        items: [
          { name: 'Video - Benvenuto + presentazione ADC Group', link: links['backoffice_video_benvenuto'], type: 'video' },
          { name: 'Flashcards - ADC group', link: links['backoffice_flashcards_adcgroup'], type: 'flashcards' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Quiz 1 - ADC Group', link: links['backoffice_quiz1'], type: 'quiz' }
        ]
      },
      {
        title: 'Causatività ed Eccellenza + Policies',
        items: [
          { name: 'Video - Causatività ed Eccellenza', link: links['backoffice_video_causativity'], type: 'video' },
          { name: 'Video - Policies e valore', link: links['backoffice_video_policies'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Flashcards - Causatività ed Eccellenza + Policies e valore', link: links['backoffice_flashcards_causpol'], type: 'flashcards' },
          { name: 'Quiz 2 - Causatività ed Eccellenza + Policies e valore', link: links['backoffice_quiz2'], type: 'quiz' }
        ]
      },
      {
        title: 'Mansionario Centralino',
        items: [
          { name: 'Video - Mansionario - Centralino', link: links['centralino_video_mansionario'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Flashcards - Mansionario - Centralino', link: links['centralino_flashcards_mansionario'], type: 'flashcards' },
          { name: 'Quiz 3 - Mansionario - Centralino', link: links['centralino_quiz3'], type: 'quiz' }
        ]
      },
      {
        title: 'Training Base Orisdent',
        items: [
          { name: 'Training base Orisdent', link: links['backoffice_video_orisdent'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Flashcards - Orisdent', link: links['backoffice_flashcards_orisdent'], type: 'flashcards' },
          { name: 'Quiz 4 - Orisdent', link: links['backoffice_quiz4'], type: 'quiz' },
          { name: 'Formazione Orisdent con LUCA PELLEGRINI', link: links['luca_pellegrini'], type: 'document' }
        ]
      },
      {
        title: 'Training Dentale',
        items: [
          { name: 'Training dentale', link: links['backoffice_video_dentale'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Quiz 5', link: links['backoffice_quiz5'], type: 'quiz' },
          { name: 'Training - Viaggio del dentista', link: links['backoffice_training_viaggio'], type: 'video' },
          { name: 'Flashcards', link: links['backoffice_flashcards_viaggio'], type: 'flashcards' },
          { name: 'Quiz 6', link: links['backoffice_quiz6'], type: 'quiz' }
        ]
      },
      {
        title: 'Assicurazioni',
        items: [
          { name: 'Operational Check In Check Out Flow', link: '', type: 'text' },
          { name: 'Gestire le Assicurazioni', link: '', type: 'text' },
          { name: 'Video assicurazione', link: links['backoffice_video_assicurazioni'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Convenzioni - Flashcards', link: links['backoffice_flashcards_assicurazioni'], type: 'flashcards' },
          { name: 'Quiz 7 - Assicurazioni', link: links['backoffice_quiz7'], type: 'quiz' }
        ]
      }
    ]
  },
  {
    name: 'Check In',
    uploadForm: links['checkin_folder'],
    modules: [
      {
        title: 'Benvenuto + Presentazione ADC Group',
        items: [
          { name: 'Video - Benvenuto + presentazione ADC Group', link: links['backoffice_video_benvenuto'], type: 'video' },
          { name: 'Flashcards - ADC group', link: links['backoffice_flashcards_adcgroup'], type: 'flashcards' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Quiz 1 - ADC Group', link: links['backoffice_quiz1'], type: 'quiz' }
        ]
      },
      {
        title: 'Causatività ed Eccellenza + Policies',
        items: [
          { name: 'Video - Causatività ed Eccellenza', link: links['backoffice_video_causativity'], type: 'video' },
          { name: 'Video - Policies e valore', link: links['backoffice_video_policies'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Flashcards - Causatività ed Eccellenza + Policies e valore', link: links['backoffice_flashcards_causpol'], type: 'flashcards' },
          { name: 'Quiz 2 - Causatività ed Eccellenza + Policies e valore', link: links['backoffice_quiz2'], type: 'quiz' }
        ]
      },
      {
        title: 'Mansionario Check In',
        items: [
          { name: 'Video - Mansionario - Check In', link: links['checkin_video_mansionario'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Flashcards - Check In', link: links['checkin_flashcards_mansionario'], type: 'flashcards' },
          { name: 'Quiz 3 - Mansionario - Check In', link: links['checkin_quiz3'], type: 'quiz' }
        ]
      },
      {
        title: 'Training Base Orisdent',
        items: [
          { name: 'Training base Orisdent', link: links['backoffice_video_orisdent'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Flashcards - Orisdent', link: links['backoffice_flashcards_orisdent'], type: 'flashcards' },
          { name: 'Quiz 4 - Orisdent', link: links['backoffice_quiz4'], type: 'quiz' },
          { name: 'Formazione Orisdent con LUCA PELLEGRINI', link: links['luca_pellegrini'], type: 'document' }
        ]
      },
      {
        title: 'Training Dentale',
        items: [
          { name: 'Training dentale', link: links['backoffice_video_dentale'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Quiz 5', link: links['backoffice_quiz5'], type: 'quiz' },
          { name: 'Training - Viaggio del dentista', link: links['backoffice_training_viaggio'], type: 'video' },
          { name: 'Flashcards', link: links['backoffice_flashcards_viaggio'], type: 'flashcards' },
          { name: 'Quiz 6', link: links['backoffice_quiz6'], type: 'quiz' }
        ]
      },
      {
        title: 'Assicurazioni',
        items: [
          { name: 'Operational Check In Check Out Flow', link: '', type: 'text' },
          { name: 'Gestire le Assicurazioni', link: '', type: 'text' },
          { name: 'Video assicurazione', link: links['backoffice_video_assicurazioni'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Convenzioni - Flashcards', link: links['backoffice_flashcards_assicurazioni'], type: 'flashcards' },
          { name: 'Quiz 7 - Assicurazioni', link: links['backoffice_quiz7'], type: 'quiz' }
        ]
      }
    ]
  },
  {
    name: 'Check Out',
    uploadForm: links['checkout_folder'],
    modules: [
      {
        title: 'Benvenuto + Presentazione ADC Group',
        items: [
          { name: 'Video - Benvenuto + presentazione ADC Group', link: links['backoffice_video_benvenuto'], type: 'video' },
          { name: 'Flashcards - ADC group', link: links['backoffice_flashcards_adcgroup'], type: 'flashcards' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Quiz 1 - ADC Group', link: links['backoffice_quiz1'], type: 'quiz' }
        ]
      },
      {
        title: 'Causatività ed Eccellenza + Policies',
        items: [
          { name: 'Video - Causatività ed Eccellenza', link: links['backoffice_video_causativity'], type: 'video' },
          { name: 'Video - Policies e valore', link: links['backoffice_video_policies'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Flashcards - Causatività ed Eccellenza + Policies e valore', link: links['backoffice_flashcards_causpol'], type: 'flashcards' },
          { name: 'Quiz 2 - Causatività ed Eccellenza + Policies e valore', link: links['backoffice_quiz2'], type: 'quiz' }
        ]
      },
      {
        title: 'Mansionario Check Out',
        items: [
          { name: 'Video - Mansionario - Check Out', link: links['checkout_video_mansionario'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Flashcards - Mansionario - Check Out', link: links['checkout_flashcards_mansionario'], type: 'flashcards' },
          { name: 'Quiz 3 - Mansionario - Check Out', link: links['checkout_quiz3'], type: 'quiz' }
        ]
      },
      {
        title: 'Training Base Orisdent',
        items: [
          { name: 'Training base Orisdent', link: links['backoffice_video_orisdent'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Flashcards - Orisdent', link: links['backoffice_flashcards_orisdent'], type: 'flashcards' },
          { name: 'Quiz 4 - Orisdent', link: links['backoffice_quiz4'], type: 'quiz' },
          { name: 'Formazione Orisdent con LUCA PELLEGRINI', link: links['luca_pellegrini'], type: 'document' }
        ]
      },
      {
        title: 'Training Dentale',
        items: [
          { name: 'Training dentale', link: links['backoffice_video_dentale'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Quiz 5', link: links['backoffice_quiz5'], type: 'quiz' },
          { name: 'Training - Viaggio del dentista', link: links['backoffice_training_viaggio'], type: 'video' },
          { name: 'Flashcards', link: links['backoffice_flashcards_viaggio'], type: 'flashcards' },
          { name: 'Quiz 6', link: links['backoffice_quiz6'], type: 'quiz' }
        ]
      },
      {
        title: 'Assicurazioni',
        items: [
          { name: 'Operational Check In Check Out Flow', link: '', type: 'text' },
          { name: 'Gestire le Assicurazioni', link: '', type: 'text' },
          { name: 'Video assicurazione', link: links['backoffice_video_assicurazioni'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Convenzioni - Flashcards', link: links['backoffice_flashcards_assicurazioni'], type: 'flashcards' },
          { name: 'Quiz 7 - Assicurazioni', link: links['backoffice_quiz7'], type: 'quiz' }
        ]
      }
    ]
  },
  {
    name: 'Finance//Amministrazione//Contabilità',
    uploadForm: links['finance_folder'],
    modules: [
      {
        title: 'Benvenuto + Presentazione ADC Group',
        items: [
          { name: 'Video - Benvenuto + presentazione ADC Group', link: links['backoffice_video_benvenuto'], type: 'video' },
          { name: 'Flashcards - ADC group', link: links['backoffice_flashcards_adcgroup'], type: 'flashcards' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Quiz 1 - ADC Group', link: links['backoffice_quiz1'], type: 'quiz' }
        ]
      },
      {
        title: 'Causatività ed Eccellenza + Policies',
        items: [
          { name: 'Video - Causatività ed Eccellenza', link: links['backoffice_video_causativity'], type: 'video' },
          { name: 'Video - Policies e valore', link: links['backoffice_video_policies'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Flashcards - Causatività ed Eccellenza + Policies e valore', link: links['backoffice_flashcards_causpol'], type: 'flashcards' },
          { name: 'Quiz 2 - Causatività ed Eccellenza + Policies e valore', link: links['backoffice_quiz2'], type: 'quiz' }
        ]
      },
      {
        title: 'Mansionario Finance',
        items: [
          { name: 'Video - Mansionario', link: links['finance_video_mansionario'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Flashcards - Mansionario', link: links['finance_flashcards_mansionario'], type: 'flashcards' },
          { name: 'Quiz 3 - Mansionario', link: links['finance_quiz3'], type: 'quiz' }
        ]
      },
      {
        title: 'Training Base Orisdent',
        items: [
          { name: 'Training base Orisdent', link: links['backoffice_video_orisdent'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Flashcards - Orisdent', link: links['backoffice_flashcards_orisdent'], type: 'flashcards' },
          { name: 'Quiz 4 - Orisdent', link: links['backoffice_quiz4'], type: 'quiz' },
          { name: 'Formazione Orisdent con LUCA PELLEGRINI', link: links['luca_pellegrini'], type: 'document' }
        ]
      },
      {
        title: 'Training Dentale',
        items: [
          { name: 'Training dentale', link: links['backoffice_video_dentale'], type: 'video' },
          { name: 'Chat - AI ADC Group', link: links['chat_ai'], type: 'chat' },
          { name: 'Quiz 5', link: links['backoffice_quiz5'], type: 'quiz' },
          { name: 'Training - Viaggio del dentista', link: links['backoffice_training_viaggio'], type: 'video' },
          { name: 'Flashcards', link: links['backoffice_flashcards_viaggio'], type: 'flashcards' },
          { name: 'Quiz 6', link: links['backoffice_quiz6'], type: 'quiz' }
        ]
      }
    ]
  }
];

// Gerar data.js
const jsContent = `const roles = ${JSON.stringify(roles, null, 2)};`;

fs.writeFileSync(path.join(__dirname, 'data.js'), jsContent);
console.log('✅ data.js criado com ESTRUTURA COMPLETA!');
console.log('📊 Roles:', roles.map(r => r.name).join(', '));
console.log('📚 Módulos por role:', roles[0].modules.length);
console.log('✨ Cada módulo possui múltiplos itens com links individuais');
