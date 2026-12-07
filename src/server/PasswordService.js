/**
 * Hashing kata sandi dengan PBKDF2-HMAC-SHA256 + salt acak per akun.
 *
 * Apps Script tidak menyediakan Argon2 atau bcrypt, jadi PBKDF2 dibangun dari
 * Utilities.computeHmacSha256Signature. Jumlah iterasi disimpan di dalam hash sehingga
 * bisa dinaikkan kapan saja tanpa memutus akun lama (hash diperbarui saat login berikutnya).
 *
 * Format: pbkdf2_sha256$<iterasi>$<salt hex>$<hash hex>
 */
var Password_ = (function () {
  var PREFIX = 'pbkdf2_sha256';

  function iterations() {
    var fromProps = Util_.toInt(Props_.get(Config_.PROPS.PASSWORD_HASH_ITERATIONS), 0);
    return fromProps >= 1000 ? fromProps : Config_.PASSWORD.DEFAULT_ITERATIONS;
  }

  function hmac(keyBytes, messageBytes) {
    return Utilities.computeHmacSha256Signature(messageBytes, keyBytes);
  }

  function hexToBytes(hex) {
    var out = [];
    for (var i = 0; i < hex.length; i += 2) {
      var v = parseInt(hex.substr(i, 2), 16);
      out.push(v > 127 ? v - 256 : v);
    }
    return out;
  }

  /** PBKDF2 satu blok (32 byte keluaran = panjang SHA-256). */
  function pbkdf2(passwordBytes, saltBytes, rounds) {
    var block = saltBytes.concat([0, 0, 0, 1]);
    var u = hmac(passwordBytes, block);
    var result = u.slice();
    for (var i = 1; i < rounds; i++) {
      u = hmac(passwordBytes, u);
      for (var j = 0; j < result.length; j++) result[j] ^= u[j];
    }
    return result;
  }

  function randomSalt() {
    var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid());
    return bytes.slice(0, 16);
  }

  function passwordBytes(password) {
    return Utilities.newBlob(String(password)).getBytes();
  }

  function hash(password, rounds) {
    rounds = rounds || iterations();
    var salt = randomSalt();
    var derived = pbkdf2(passwordBytes(password), salt, rounds);
    return [PREFIX, rounds, Util_.bytesToHex(salt), Util_.bytesToHex(derived)].join('$');
  }

  function verify(stored, password) {
    var parts = String(stored || '').split('$');
    if (parts.length !== 4 || parts[0] !== PREFIX) return false;
    var rounds = Util_.toInt(parts[1], 0);
    if (rounds < 1) return false;
    var derived = pbkdf2(passwordBytes(password), hexToBytes(parts[2]), rounds);
    return Util_.safeEqual(Util_.bytesToHex(derived), parts[3]);
  }

  function needsRehash(stored) {
    var parts = String(stored || '').split('$');
    return parts[0] !== PREFIX || Util_.toInt(parts[1], 0) < iterations();
  }

  /** Mengembalikan pesan error bila kata sandi tidak memenuhi aturan, atau '' bila valid. */
  function policyError(password, username) {
    password = String(password || '');
    if (password.length < Config_.PASSWORD.MIN_LENGTH) return 'Kata sandi minimal ' + Config_.PASSWORD.MIN_LENGTH + ' karakter.';
    if (password.length > Config_.PASSWORD.MAX_LENGTH) return 'Kata sandi maksimal ' + Config_.PASSWORD.MAX_LENGTH + ' karakter.';
    if (!/[A-Za-z]/.test(password) || !/[0-9]/.test(password)) return 'Kata sandi harus berisi huruf dan angka.';
    if (username && password.toLowerCase().indexOf(String(username).toLowerCase()) !== -1) {
      return 'Kata sandi tidak boleh mengandung username.';
    }
    return '';
  }

  /** Kata sandi sementara, mis. k7Qm-Xp2a-9wHt. Tanpa karakter yang mudah tertukar. */
  function temporary() {
    var alphabet = 'abcdefghjkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789';
    while (true) {
      var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid());
      var raw = '';
      for (var i = 0; i < 12; i++) raw += alphabet.charAt((bytes[i] & 0xff) % alphabet.length);
      if (/[0-9]/.test(raw) && /[A-Za-z]/.test(raw)) {
        return raw.slice(0, 4) + '-' + raw.slice(4, 8) + '-' + raw.slice(8, 12);
      }
    }
  }

  return {
    hash: hash,
    verify: verify,
    needsRehash: needsRehash,
    policyError: policyError,
    temporary: temporary,
    iterations: iterations,
    _pbkdf2: pbkdf2
  };
})();
