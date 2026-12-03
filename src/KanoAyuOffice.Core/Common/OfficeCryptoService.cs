using System.Buffers;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;

namespace KanoAyuOffice.Core.Common;

public enum PasswordErrorKind
{
    PasswordRequired,
    InvalidPassword,
    UnsupportedAlgorithm
}

public sealed class OfficePasswordException : IOException
{
    public PasswordErrorKind Kind { get; }

    public OfficePasswordException(PasswordErrorKind kind, string message) : base(message)
    {
        Kind = kind;
    }
}

public static class OfficeCryptoService
{
    private const int SegmentSize = 4096;
    private const int AgileSpinCount = 100000;

    private static readonly byte[] VerifierInputBlock = { 0xFE, 0xA7, 0xD2, 0x76, 0x3B, 0x4B, 0x9E, 0x79 };
    private static readonly byte[] VerifierHashBlock = { 0xD7, 0xAA, 0x0F, 0x6D, 0x30, 0x61, 0x34, 0x4E };
    private static readonly byte[] EncryptedKeyBlock = { 0x14, 0x6E, 0x0B, 0xE7, 0xAB, 0xAC, 0xD0, 0xD6 };
    private static readonly byte[] HmacKeyBlock = { 0x5F, 0xB2, 0xAD, 0x01, 0x0C, 0xB9, 0xE1, 0xF6 };
    private static readonly byte[] HmacValBlock = { 0xA0, 0x67, 0x7F, 0x02, 0xB2, 0x2C, 0x84, 0x33 };

    public static bool IsEncryptedFile(string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
        {
            return false;
        }

        byte[] bytes = File.ReadAllBytes(filePath);
        return IsEncryptedPackage(bytes);
    }

    public static bool IsEncryptedPackage(byte[] rawBytes)
    {
        if (!Ole2CompoundFile.IsOle2Header(rawBytes))
        {
            return false;
        }

        try
        {
            var cfb = Ole2CompoundFile.Open(rawBytes);
            if (cfb.HasStream("EncryptionInfo") && cfb.HasStream("EncryptedPackage"))
            {
                return true;
            }

            byte[]? wb = cfb.GetStream("Workbook") ?? cfb.GetStream("Book");
            return wb != null && HasBiffFilePass(wb);
        }
        catch
        {
            return false;
        }
    }

    public static bool IsOoxmlEncrypted(byte[] rawBytes)
    {
        if (!Ole2CompoundFile.IsOle2Header(rawBytes))
        {
            return false;
        }

        try
        {
            var cfb = Ole2CompoundFile.Open(rawBytes);
            return cfb.HasStream("EncryptionInfo") && cfb.HasStream("EncryptedPackage");
        }
        catch
        {
            return false;
        }
    }

    private static bool HasBiffFilePass(byte[] workbookStream)
    {
        int pos = 0;
        int scanned = 0;

        while (pos + 4 <= workbookStream.Length && scanned < 25)
        {
            ushort recId = BitConverter.ToUInt16(workbookStream, pos);
            ushort recLen = BitConverter.ToUInt16(workbookStream, pos + 2);

            if (recId == 0x002F)
            {
                return true;
            }

            if (recId == 0x000A)
            {
                return false;
            }

            pos += 4 + recLen;
            scanned++;
        }

        return false;
    }

    public static byte[] DecryptPackage(byte[] ole2Bytes, string password)
    {
        if (string.IsNullOrEmpty(password))
        {
            throw new OfficePasswordException(PasswordErrorKind.PasswordRequired, "このドキュメントはパスワードで保護されています。");
        }

        var cfb = Ole2CompoundFile.Open(ole2Bytes);
        byte[]? info = cfb.GetStream("EncryptionInfo");
        byte[]? encPkg = cfb.GetStream("EncryptedPackage");

        if (info == null || info.Length < 8 || encPkg == null || encPkg.Length < 8)
        {
            throw new InvalidDataException("有効な暗号化 Office パッケージではありません。");
        }

        ushort vMajor = BitConverter.ToUInt16(info, 0);
        ushort vMinor = BitConverter.ToUInt16(info, 2);

        if (vMajor == 4 && vMinor == 4)
        {
            return DecryptAgile(info, encPkg, password);
        }

        if (vMinor == 2 && vMajor is 2 or 3 or 4)
        {
            return DecryptStandard(info, encPkg, password);
        }

        throw new OfficePasswordException(
            PasswordErrorKind.UnsupportedAlgorithm,
            $"未対応の暗号化バージョンです (v{vMajor}.{vMinor})。");
    }

    public static byte[] EncryptPackage(byte[] plainZipBytes, string password)
    {
        if (string.IsNullOrEmpty(password))
        {
            throw new ArgumentException("パスワードが空です。", nameof(password));
        }

        const int keyBits = 256;
        const int keyBytes = keyBits / 8;
        const int blockSize = 16;
        const int hashSize = 64;

        byte[] keyDataSalt = RandomNumberGenerator.GetBytes(16);
        byte[] pSalt = RandomNumberGenerator.GetBytes(16);
        byte[] secretKey = RandomNumberGenerator.GetBytes(keyBytes);
        byte[] verifierInput = RandomNumberGenerator.GetBytes(16);
        byte[] hmacKey = RandomNumberGenerator.GetBytes(hashSize);

        byte[] spun = ComputeSpunHash(password, pSalt, AgileSpinCount, "SHA512");
        byte[] kVerInput = DeriveAgileKey(spun, VerifierInputBlock, keyBytes, "SHA512");
        byte[] kVerHash = DeriveAgileKey(spun, VerifierHashBlock, keyBytes, "SHA512");
        byte[] kEncKey = DeriveAgileKey(spun, EncryptedKeyBlock, keyBytes, "SHA512");

        byte[] encVerInput = AesCbcEncrypt(verifierInput, kVerInput, pSalt);
        byte[] verHashPlain = ComputeHash(verifierInput, "SHA512");
        byte[] encVerHash = AesCbcEncrypt(verHashPlain, kVerHash, pSalt);
        byte[] encKeyVal = AesCbcEncrypt(secretKey, kEncKey, pSalt);

        byte[] encryptedPkg = EncryptSegments(plainZipBytes, secretKey, keyDataSalt, blockSize, "SHA512");

        byte[] hmacKeyIv = DeriveSegmentIv(keyDataSalt, HmacKeyBlock, blockSize, "SHA512");
        byte[] encHmacKey = AesCbcEncrypt(hmacKey, secretKey, hmacKeyIv);

        byte[] hmacVal;
        using (var hmac = new HMACSHA512(hmacKey))
        {
            hmacVal = hmac.ComputeHash(encryptedPkg);
        }

        byte[] hmacValIv = DeriveSegmentIv(keyDataSalt, HmacValBlock, blockSize, "SHA512");
        byte[] encHmacVal = AesCbcEncrypt(hmacVal, secretKey, hmacValIv);

        byte[] encInfo = BuildAgileInfoBytes(
            keyDataSalt,
            pSalt,
            encVerInput,
            encVerHash,
            encKeyVal,
            encHmacKey,
            encHmacVal);

        var cfb = new Ole2CompoundFile();
        cfb.SetStream("EncryptionInfo", encInfo);
        cfb.SetStream("EncryptedPackage", encryptedPkg);
        return cfb.ToArray();
    }

    private static byte[] DecryptAgile(byte[] info, byte[] encPkg, string password)
    {
        string xmlText = Encoding.UTF8.GetString(info, 8, info.Length - 8).TrimEnd('\0');
        XDocument xdoc = XDocument.Parse(xmlText);
        XNamespace encNs = "http://schemas.microsoft.com/office/2006/encryption";
        XNamespace pwdNs = "http://schemas.microsoft.com/office/2006/keyEncryptor/password";

        XElement? keyData = xdoc.Root?.Element(encNs + "keyData");
        XElement? encKeyEl = xdoc.Root?.Descendants(pwdNs + "encryptedKey").FirstOrDefault();

        if (keyData == null || encKeyEl == null)
        {
            throw new OfficePasswordException(PasswordErrorKind.UnsupportedAlgorithm, "Agile 暗号化ヘッダーの解析に失敗しました。");
        }

        byte[] kdSalt = Convert.FromBase64String((string)keyData.Attribute("saltValue")!);
        int kdBlock = (int)keyData.Attribute("blockSize")!;
        string kdHash = (string)keyData.Attribute("hashAlgorithm")!;

        int spinCount = (int)encKeyEl.Attribute("spinCount")!;
        byte[] pSalt = Convert.FromBase64String((string)encKeyEl.Attribute("saltValue")!);
        int pBlock = (int)encKeyEl.Attribute("blockSize")!;
        int pKeyBytes = (int)encKeyEl.Attribute("keyBits")! / 8;
        int pHashSize = (int)encKeyEl.Attribute("hashSize")!;
        string pHash = (string)encKeyEl.Attribute("hashAlgorithm")!;

        byte[] encVerInput = Convert.FromBase64String((string)encKeyEl.Attribute("encryptedVerifierHashInput")!);
        byte[] encVerHash = Convert.FromBase64String((string)encKeyEl.Attribute("encryptedVerifierHashValue")!);
        byte[] encKeyVal = Convert.FromBase64String((string)encKeyEl.Attribute("encryptedKeyValue")!);

        byte[] pIv = FitBytes(pSalt, pBlock, 0x36);
        byte[] spun = ComputeSpunHash(password, pSalt, spinCount, pHash);

        byte[] kVerInput = DeriveAgileKey(spun, VerifierInputBlock, pKeyBytes, pHash);
        byte[] kVerHash = DeriveAgileKey(spun, VerifierHashBlock, pKeyBytes, pHash);
        byte[] kEncKey = DeriveAgileKey(spun, EncryptedKeyBlock, pKeyBytes, pHash);

        byte[] decVerInput = AesCbcDecrypt(encVerInput, kVerInput, pIv);
        byte[] decVerHash = AesCbcDecrypt(encVerHash, kVerHash, pIv);
        byte[] actualHash = ComputeHash(decVerInput, pHash);

        int compareLen = Math.Min(pHashSize, Math.Min(actualHash.Length, decVerHash.Length));
        if (!CryptographicOperations.FixedTimeEquals(actualHash.AsSpan(0, compareLen), decVerHash.AsSpan(0, compareLen)))
        {
            throw new OfficePasswordException(PasswordErrorKind.InvalidPassword, "パスワードが正しくありません。");
        }

        int kdKeyBytes = (int)keyData.Attribute("keyBits")! / 8;
        byte[] decKeyFull = AesCbcDecrypt(encKeyVal, kEncKey, pIv);
        byte[] secretKey = FitBytes(decKeyFull, kdKeyBytes, 0x00);

        return DecryptSegments(encPkg, secretKey, kdSalt, kdBlock, kdHash);
    }

    private static byte[] DecryptStandard(byte[] info, byte[] encPkg, string password)
    {
        if (info.Length < 12)
        {
            throw new InvalidDataException("Standard EncryptionInfo が短すぎます。");
        }

        int headerSize = BitConverter.ToInt32(info, 8);
        int headerStart = 12;
        if (headerStart + headerSize + 40 > info.Length)
        {
            throw new InvalidDataException("Standard EncryptionInfo のヘッダー範囲が不正です。");
        }

        int keyBits = BitConverter.ToInt32(info, headerStart + 16);
        int keyBytes = keyBits <= 0 ? 16 : keyBits / 8;

        int verPos = headerStart + headerSize;
        int saltSize = BitConverter.ToInt32(info, verPos);
        if (saltSize != 16 || verPos + 4 + 16 + 16 + 4 + 32 > info.Length)
        {
            throw new OfficePasswordException(PasswordErrorKind.UnsupportedAlgorithm, "未対応の Standard 暗号化ベリファイア形式です。");
        }

        byte[] salt = new byte[16];
        Buffer.BlockCopy(info, verPos + 4, salt, 0, 16);

        byte[] encVerifier = new byte[16];
        Buffer.BlockCopy(info, verPos + 20, encVerifier, 0, 16);

        int verHashSize = BitConverter.ToInt32(info, verPos + 36);
        byte[] encVerHash = new byte[32];
        Buffer.BlockCopy(info, verPos + 40, encVerHash, 0, 32);

        byte[] key = DeriveStandardKey(password, salt, keyBytes);
        byte[] decVerifier = AesEcbDecrypt(encVerifier, key);
        byte[] decVerHash = AesEcbDecrypt(encVerHash, key);
        byte[] calcHash = SHA1.HashData(decVerifier);

        int cmpLen = Math.Min(verHashSize, Math.Min(calcHash.Length, decVerHash.Length));
        if (!CryptographicOperations.FixedTimeEquals(calcHash.AsSpan(0, cmpLen), decVerHash.AsSpan(0, cmpLen)))
        {
            throw new OfficePasswordException(PasswordErrorKind.InvalidPassword, "パスワードが正しくありません。");
        }

        ulong origSize = BitConverter.ToUInt64(encPkg, 0);
        int encLen = ((encPkg.Length - 8) / 16) * 16;
        byte[] cipher = new byte[encLen];
        Buffer.BlockCopy(encPkg, 8, cipher, 0, encLen);

        byte[] plain = AesEcbDecrypt(cipher, key);
        int finalLen = (int)Math.Min((ulong)plain.Length, origSize);
        if (plain.Length != finalLen)
        {
            Array.Resize(ref plain, finalLen);
        }

        return plain;
    }

    private static byte[] DeriveStandardKey(string password, byte[] salt, int keyBytes)
    {
        byte[] spun = ComputeSpunHash(password, salt, 50000, "SHA1");

        byte[] finalInput = new byte[spun.Length + 4];
        Buffer.BlockCopy(spun, 0, finalInput, 0, spun.Length);
        byte[] hFinal = SHA1.HashData(finalInput);

        byte[] x1 = new byte[64];
        byte[] x2 = new byte[64];
        Array.Fill(x1, (byte)0x36);
        Array.Fill(x2, (byte)0x5C);

        for (int i = 0; i < hFinal.Length; i++)
        {
            x1[i] ^= hFinal[i];
            x2[i] ^= hFinal[i];
        }

        byte[] h1 = SHA1.HashData(x1);
        byte[] h2 = SHA1.HashData(x2);

        byte[] derived = new byte[h1.Length + h2.Length];
        Buffer.BlockCopy(h1, 0, derived, 0, h1.Length);
        Buffer.BlockCopy(h2, 0, derived, h1.Length, h2.Length);

        return FitBytes(derived, keyBytes, 0x00);
    }

    private static byte[] ComputeSpunHash(string password, byte[] salt, int spinCount, string hashAlg)
    {
        byte[] pwdBytes = Encoding.Unicode.GetBytes(password);
        byte[] initBuf = new byte[salt.Length + pwdBytes.Length];
        Buffer.BlockCopy(salt, 0, initBuf, 0, salt.Length);
        Buffer.BlockCopy(pwdBytes, 0, initBuf, salt.Length, pwdBytes.Length);

        using HashAlgorithm hasher = CreateHasher(hashAlg);
        byte[] h = hasher.ComputeHash(initBuf);

        byte[] stepBuf = ArrayPool<byte>.Shared.Rent(4 + h.Length);
        try
        {
            int totalLen = 4 + h.Length;
            for (int i = 0; i < spinCount; i++)
            {
                stepBuf[0] = (byte)(i & 0xFF);
                stepBuf[1] = (byte)((i >> 8) & 0xFF);
                stepBuf[2] = (byte)((i >> 16) & 0xFF);
                stepBuf[3] = (byte)((i >> 24) & 0xFF);
                Buffer.BlockCopy(h, 0, stepBuf, 4, h.Length);
                hasher.TryComputeHash(stepBuf.AsSpan(0, totalLen), h, out _);
            }
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(stepBuf, clearArray: true);
        }

        return h;
    }

    private static byte[] DeriveAgileKey(byte[] spunHash, ReadOnlySpan<byte> blockKey, int targetBytes, string hashAlg)
    {
        byte[] combined = new byte[spunHash.Length + blockKey.Length];
        Buffer.BlockCopy(spunHash, 0, combined, 0, spunHash.Length);
        blockKey.CopyTo(combined.AsSpan(spunHash.Length));

        byte[] hashed = ComputeHash(combined, hashAlg);
        return FitBytes(hashed, targetBytes, 0x36);
    }

    private static byte[] DeriveSegmentIv(byte[] salt, ReadOnlySpan<byte> blockKey, int blockSize, string hashAlg)
    {
        byte[] combined = new byte[salt.Length + blockKey.Length];
        Buffer.BlockCopy(salt, 0, combined, 0, salt.Length);
        blockKey.CopyTo(combined.AsSpan(salt.Length));

        byte[] hashed = ComputeHash(combined, hashAlg);
        return FitBytes(hashed, blockSize, 0x36);
    }

    private static byte[] EncryptSegments(byte[] plain, byte[] secretKey, byte[] kdSalt, int blockSize, string hashAlg)
    {
        using var outMs = new MemoryStream(plain.Length + 64);
        outMs.Write(BitConverter.GetBytes((ulong)plain.Length), 0, 8);

        int segIdx = 0;
        byte[] segIdxBytes = new byte[4];

        for (int offset = 0; offset < plain.Length; offset += SegmentSize)
        {
            int rawLen = Math.Min(SegmentSize, plain.Length - offset);
            int paddedLen = ((rawLen + blockSize - 1) / blockSize) * blockSize;
            byte[] chunk = new byte[paddedLen];
            Buffer.BlockCopy(plain, offset, chunk, 0, rawLen);

            BitConverter.TryWriteBytes(segIdxBytes, segIdx);
            byte[] iv = DeriveSegmentIv(kdSalt, segIdxBytes, blockSize, hashAlg);
            byte[] cipher = AesCbcEncrypt(chunk, secretKey, iv);
            outMs.Write(cipher, 0, cipher.Length);
            segIdx++;
        }

        return outMs.ToArray();
    }

    private static byte[] DecryptSegments(byte[] encPkg, byte[] secretKey, byte[] kdSalt, int blockSize, string hashAlg)
    {
        ulong origSize = BitConverter.ToUInt64(encPkg, 0);
        int outLen = (int)Math.Min(origSize, (ulong)Math.Max(0, encPkg.Length - 8));
        byte[] output = new byte[outLen];

        int inOffset = 8;
        int outOffset = 0;
        int segIdx = 0;
        byte[] segIdxBytes = new byte[4];

        while (outOffset < outLen && inOffset < encPkg.Length)
        {
            int encChunkLen = Math.Min(SegmentSize, encPkg.Length - inOffset);
            int alignedLen = (encChunkLen / blockSize) * blockSize;
            if (alignedLen == 0)
            {
                break;
            }

            byte[] cipher = new byte[alignedLen];
            Buffer.BlockCopy(encPkg, inOffset, cipher, 0, alignedLen);

            BitConverter.TryWriteBytes(segIdxBytes, segIdx);
            byte[] iv = DeriveSegmentIv(kdSalt, segIdxBytes, blockSize, hashAlg);
            byte[] plain = AesCbcDecrypt(cipher, secretKey, iv);

            int copyLen = Math.Min(plain.Length, outLen - outOffset);
            Buffer.BlockCopy(plain, 0, output, outOffset, copyLen);

            inOffset += alignedLen;
            outOffset += copyLen;
            segIdx++;
        }

        return output;
    }

    private static byte[] BuildAgileInfoBytes(
        byte[] keyDataSalt,
        byte[] pSalt,
        byte[] encVerInput,
        byte[] encVerHash,
        byte[] encKeyVal,
        byte[] encHmacKey,
        byte[] encHmacVal)
    {
        string xml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<encryption xmlns=\"http://schemas.microsoft.com/office/2006/encryption\" " +
            "xmlns:p=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\" " +
            "xmlns:c=\"http://schemas.microsoft.com/office/2006/keyEncryptor/certificate\">" +
            $"<keyData saltSize=\"16\" blockSize=\"16\" keyBits=\"256\" hashSize=\"64\" cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\" hashAlgorithm=\"SHA512\" saltValue=\"{Convert.ToBase64String(keyDataSalt)}\"/>" +
            $"<dataIntegrity encryptedHmacKey=\"{Convert.ToBase64String(encHmacKey)}\" encryptedHmacValue=\"{Convert.ToBase64String(encHmacVal)}\"/>" +
            "<keyEncryptors>" +
            "<keyEncryptor uri=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\">" +
            $"<p:encryptedKey spinCount=\"{AgileSpinCount}\" saltSize=\"16\" blockSize=\"16\" keyBits=\"256\" hashSize=\"64\" cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\" hashAlgorithm=\"SHA512\" " +
            $"saltValue=\"{Convert.ToBase64String(pSalt)}\" " +
            $"encryptedVerifierHashInput=\"{Convert.ToBase64String(encVerInput)}\" " +
            $"encryptedVerifierHashValue=\"{Convert.ToBase64String(encVerHash)}\" " +
            $"encryptedKeyValue=\"{Convert.ToBase64String(encKeyVal)}\"/>" +
            "</keyEncryptor>" +
            "</keyEncryptors>" +
            "</encryption>";

        byte[] xmlBytes = Encoding.UTF8.GetBytes(xml);
        byte[] result = new byte[8 + xmlBytes.Length];
        BitConverter.GetBytes((ushort)4).CopyTo(result, 0);
        BitConverter.GetBytes((ushort)4).CopyTo(result, 2);
        BitConverter.GetBytes((uint)0x00000040).CopyTo(result, 4);
        Buffer.BlockCopy(xmlBytes, 0, result, 8, xmlBytes.Length);
        return result;
    }

    private static byte[] AesCbcEncrypt(byte[] data, byte[] key, byte[] iv)
    {
        using var aes = Aes.Create();
        aes.Key = key;
        aes.IV = FitBytes(iv, 16, 0x36);
        aes.Mode = CipherMode.CBC;
        aes.Padding = PaddingMode.None;

        using var enc = aes.CreateEncryptor();
        return enc.TransformFinalBlock(data, 0, data.Length);
    }

    private static byte[] AesCbcDecrypt(byte[] data, byte[] key, byte[] iv)
    {
        using var aes = Aes.Create();
        aes.Key = key;
        aes.IV = FitBytes(iv, 16, 0x36);
        aes.Mode = CipherMode.CBC;
        aes.Padding = PaddingMode.None;

        using var dec = aes.CreateDecryptor();
        return dec.TransformFinalBlock(data, 0, data.Length);
    }

    private static byte[] AesEcbDecrypt(byte[] data, byte[] key)
    {
        using var aes = Aes.Create();
        aes.Key = key;
        aes.Mode = CipherMode.ECB;
        aes.Padding = PaddingMode.None;

        using var dec = aes.CreateDecryptor();
        return dec.TransformFinalBlock(data, 0, data.Length);
    }

    private static byte[] ComputeHash(byte[] data, string hashAlg)
    {
        using HashAlgorithm hasher = CreateHasher(hashAlg);
        return hasher.ComputeHash(data);
    }

    private static HashAlgorithm CreateHasher(string hashAlg)
    {
        return hashAlg.ToUpperInvariant() switch
        {
            "SHA512" or "SHA-512" => SHA512.Create(),
            "SHA384" or "SHA-384" => SHA384.Create(),
            "SHA256" or "SHA-256" => SHA256.Create(),
            "SHA1" or "SHA-1" => SHA1.Create(),
            _ => throw new OfficePasswordException(PasswordErrorKind.UnsupportedAlgorithm, $"未対応のハッシュアルゴリズムです: {hashAlg}")
        };
    }

    private static byte[] FitBytes(byte[] src, int targetLen, byte padByte)
    {
        byte[] dst = new byte[targetLen];
        int copyLen = Math.Min(src.Length, targetLen);
        Buffer.BlockCopy(src, 0, dst, 0, copyLen);

        for (int i = copyLen; i < targetLen; i++)
        {
            dst[i] = padByte;
        }

        return dst;
    }
}
