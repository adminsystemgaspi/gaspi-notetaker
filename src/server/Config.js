/**
 * Konfigurasi dan konstanta aplikasi.
 *
 * Aturan penamaan di project ini:
 * - Fungsi top-level TANPA garis bawah di akhir bisa dipanggil dari browser lewat
 *   google.script.run. Karena itu hanya api(), doGet(), doPost(), dan fungsi setup
 *   yang tidak berakhiran "_".
 * - Modul lain ditulis sebagai objek (mis. Db_, Auth_) yang tidak bisa dipanggil
 *   dari browser.
 */

var APP_NAME = 'Gaspi AI Meeting Note Taker';
var APP_VERSION = '0.1.0';

var Config_ = {
  MAX_ACCOUNTS: 10,

  ROLES: { SUPERADMIN: 'superadmin', USER: 'user' },
  USER_STATUS: { ACTIVE: 'active', INACTIVE: 'inactive' },

  // Status meeting. Alur utama: queued -> processing -> completed / failed.
  // Status antara lain (preprocessing dst.) tetap dikenali untuk data lama dan AI Worker opsional.
  MEETING_STATUS: {
    QUEUED: 'queued',
    PROCESSING: 'processing',
    PREPROCESSING: 'preprocessing',
    TRANSCRIBING: 'transcribing',
    DIARIZING: 'diarizing',
    SUMMARIZING: 'summarizing',
    AWAITING_REVIEW: 'awaiting_review',
    GENERATING_DOCUMENT: 'generating_document',
    COMPLETED: 'completed',
    FAILED: 'failed'
  },

  // Status antrean di sheet ProcessingQueue.
  QUEUE_STATUS: { PENDING: 'pending', CLAIMED: 'claimed', DONE: 'done', FAILED: 'failed' },

  SESSION: {
    IDLE_MINUTES: 60,
    ABSOLUTE_HOURS: 8
  },

  LOGIN_LIMIT: {
    MAX_FAILURES: 5,
    WINDOW_MINUTES: 15
  },

  PASSWORD: {
    MIN_LENGTH: 10,
    MAX_LENGTH: 128,
    DEFAULT_ITERATIONS: 2000
  },

  UPLOAD: {
    // Ukuran chunk wajib kelipatan 256 KiB (aturan resumable upload Google Drive).
    CHUNK_BYTES: 4 * 1024 * 1024,
    ALLOWED_AUDIO_EXTENSIONS: ['mp3', 'm4a', 'wav', 'ogg', 'oga', 'webm', 'aac', 'flac', 'mp4'],
    TEMPLATE_MAX_BYTES: 10 * 1024 * 1024,
    LOGO_MAX_BYTES: 2 * 1024 * 1024,
    DOWNLOAD_MAX_BYTES: 25 * 1024 * 1024
  },

  // Nama folder Google Drive. Folder utama berisi subfolder lain.
  FOLDERS: {
    ROOT: 'Gaspi AI Meeting Note Taker',
    RECORDINGS: 'Recordings',
    TRANSCRIPTS: 'Transcripts',
    TEMPLATES: 'Templates',
    GENERATED_MOM: 'Generated MoM',
    BACKUPS: 'System Backups'
  },

  SPREADSHEET_NAME: 'Gaspi AI Meeting Note Taker - Database',

  // Kunci Script Properties.
  PROPS: {
    SPREADSHEET_ID: 'SPREADSHEET_ID',
    ROOT_FOLDER_ID: 'ROOT_FOLDER_ID',
    RECORDINGS_FOLDER_ID: 'RECORDINGS_FOLDER_ID',
    TRANSCRIPTS_FOLDER_ID: 'TRANSCRIPTS_FOLDER_ID',
    TEMPLATES_FOLDER_ID: 'TEMPLATES_FOLDER_ID',
    GENERATED_MOM_FOLDER_ID: 'GENERATED_MOM_FOLDER_ID',
    BACKUPS_FOLDER_ID: 'BACKUPS_FOLDER_ID',
    WORKER_API_KEY: 'WORKER_API_KEY',
    PASSWORD_HASH_ITERATIONS: 'PASSWORD_HASH_ITERATIONS',
    GEMINI_API_KEY: 'GEMINI_API_KEY',
    GEMINI_MODEL: 'GEMINI_MODEL',
    GEMINI_FALLBACK_MODEL: 'GEMINI_FALLBACK_MODEL',
    PROCESSOR_LEASE: 'PROCESSOR_LEASE_UNTIL',
    PROCESSOR_TRIGGER_ID: 'PROCESSOR_TRIGGER_ID',
    BOOTSTRAP_USERNAME: 'BOOTSTRAP_SUPERADMIN_USERNAME',
    BOOTSTRAP_PASSWORD: 'BOOTSTRAP_SUPERADMIN_PASSWORD',
    BOOTSTRAP_FULL_NAME: 'BOOTSTRAP_SUPERADMIN_FULL_NAME',
    RESET_USERNAME: 'RESET_PASSWORD_USERNAME',
    RESET_PASSWORD: 'RESET_PASSWORD_NEW_PASSWORD'
  },

  /**
   * Struktur sheet. Urutan kolom adalah header di baris pertama.
   * Semua sel disimpan sebagai teks agar Sheets tidak mengubah format data.
   */
  SHEETS: {
    Users: [
      'id', 'username', 'passwordHash', 'fullName', 'jobTitle', 'role', 'status',
      'mustChangePassword', 'sessionVersion', 'lastLoginAt', 'createdAt', 'createdBy', 'updatedAt'
    ],
    // Kolom baru selalu ditambahkan di kanan agar data lama tetap terbaca (lihat Db_.ensureSchema).
    Meetings: [
      'id', 'title', 'meetingDate', 'ownerId', 'status', 'uploadedAt',
      'recordingFileId', 'recordingFileName', 'recordingMimeType', 'recordingSizeBytes',
      'transcriptFileId', 'momFileId', 'templateId', 'errorMessage', 'createdAt', 'updatedAt',
      'progressText', 'progressPercent', 'resultFileId', 'aiModel', 'processedAt'
    ],
    Templates: [
      'id', 'name', 'description', 'docxFileId', 'docxFileName', 'docxSizeBytes',
      'documentTitle', 'logoFileId', 'logoFileName', 'isActive', 'uploadedBy', 'createdAt', 'updatedAt',
      'isDefault', 'deletedAt', 'mappingFileId', 'mappingSource', 'mappingSummary', 'analyzedAt', 'docxInfo'
    ],
    ActivityLogs: [
      'id', 'timestamp', 'userId', 'username', 'action', 'status', 'targetType', 'targetId', 'details'
    ],
    SystemSettings: [
      'id', 'key', 'value', 'description', 'updatedAt', 'updatedBy'
    ],
    ProcessingQueue: [
      'id', 'meetingId', 'status', 'attempts', 'workerId', 'claimedAt', 'lastUpdateAt',
      'errorMessage', 'createdAt', 'updatedAt',
      'stage', 'nextAttemptAt', 'aiFileName', 'aiFileUri', 'aiMimeType', 'uploadUrl',
      'uploadOffset', 'segmentIndex', 'estDurationSec', 'stageAttempts'
    ]
  },

  /** Pengaturan bawaan. Bisa diubah Superadmin dari aplikasi. */
  DEFAULT_SETTINGS: [
    { key: 'recording_retention_days', value: '30', description: 'Lama rekaman disimpan sebelum dihapus otomatis (berlaku mulai fase penghapusan otomatis).' },
    { key: 'max_upload_mb', value: '500', description: 'Ukuran maksimal file rekaman dalam MB.' },
    { key: 'worker_offline_after_minutes', value: '5', description: 'AI Worker dianggap offline bila tidak mengirim heartbeat selama ini.' },
    { key: 'processor_last_run_at', value: '', description: 'Diisi otomatis setiap kali pemrosesan otomatis memeriksa antrean.' },
    { key: 'worker_last_heartbeat_at', value: '', description: 'Diisi otomatis oleh AI Worker.' },
    { key: 'worker_last_heartbeat_id', value: '', description: 'Diisi otomatis oleh AI Worker.' },
    { key: 'worker_last_heartbeat_version', value: '', description: 'Diisi otomatis oleh AI Worker.' }
  ],

  // Pengaturan yang boleh diubah dari UI, beserta batas nilainya.
  EDITABLE_SETTINGS: {
    recording_retention_days: { min: 1, max: 365 },
    max_upload_mb: { min: 1, max: 2000 },
    worker_offline_after_minutes: { min: 1, max: 120 }
  }
};

// Pemrosesan otomatis (Gemini API dari Apps Script).
Config_.PROCESSING = {
  DEFAULT_MODEL: 'gemini-3.5-flash-lite',
  SEGMENT_SECONDS: 600,          // transkrip per 10 menit agar setiap panggilan API < 60 detik
  MAX_SEGMENTS: 60,              // batas aman 10 jam
  UPLOAD_CHUNK_BYTES: 8 * 1024 * 1024,
  RUN_BUDGET_MS: 4.5 * 60 * 1000, // sisakan jarak dari batas 6 menit per eksekusi
  MAX_STAGE_ATTEMPTS: 5,
  RECURRING_MINUTES: 5,
  AUDIO_TOKENS_PER_SECOND: 32
};

Config_.ACTIVE_MEETING_STATUSES = [
  Config_.MEETING_STATUS.QUEUED,
  Config_.MEETING_STATUS.PROCESSING,
  Config_.MEETING_STATUS.PREPROCESSING,
  Config_.MEETING_STATUS.TRANSCRIBING,
  Config_.MEETING_STATUS.DIARIZING,
  Config_.MEETING_STATUS.SUMMARIZING,
  Config_.MEETING_STATUS.AWAITING_REVIEW,
  Config_.MEETING_STATUS.GENERATING_DOCUMENT
];
