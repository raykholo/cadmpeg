//! Web Push: tells a volunteer's browser the team replied, even with the portal closed.
//!
//! Messages are encrypted for the browser (RFC 8291, aes128gcm) and the request is signed with
//! the portal's VAPID key (RFC 8292). The key pair is made on first use and kept in the
//! database's settings; it is never written anywhere else.

use crate::db;
use aes_gcm::aead::{Aead, KeyInit};
use aes_gcm::{Aes128Gcm, Nonce};
use base64::engine::general_purpose::URL_SAFE_NO_PAD as B64;
use base64::Engine;
use hkdf::Hkdf;
use p256::ecdsa::signature::Signer;
use p256::ecdsa::{Signature, SigningKey};
use p256::elliptic_curve::sec1::ToEncodedPoint;
use p256::{PublicKey, SecretKey};
use rusqlite::Connection;
use sha2::Sha256;

/// The portal's VAPID key pair: the signing key and its public key for browsers (base64url).
pub fn vapid(c: &Connection) -> Result<(SigningKey, String), String> {
    let secret = match db::setting(c, "vapid_private")? {
        Some(s) => {
            let raw = B64
                .decode(s.trim())
                .map_err(|e| format!("vapid key: {e}"))?;
            SecretKey::from_slice(&raw).map_err(|e| format!("vapid key: {e}"))?
        }
        None => {
            let k = SecretKey::random(&mut rand::rngs::OsRng);
            db::set_setting(c, "vapid_private", &B64.encode(k.to_bytes()))?;
            k
        }
    };
    let public = B64.encode(secret.public_key().to_encoded_point(false).as_bytes());
    Ok((SigningKey::from(secret), public))
}

/// Encrypts `payload` for one browser subscription (RFC 8291) with the given server key and
/// salt. Returns the request body.
pub fn encrypt_with(
    payload: &[u8],
    ua_public: &[u8],
    auth: &[u8],
    as_secret: &SecretKey,
    salt: &[u8; 16],
) -> Result<Vec<u8>, String> {
    let ua =
        PublicKey::from_sec1_bytes(ua_public).map_err(|_| "bad subscription key".to_string())?;
    let as_public = as_secret.public_key().to_encoded_point(false);
    let shared = p256::ecdh::diffie_hellman(as_secret.to_nonzero_scalar(), ua.as_affine());

    // IKM from the shared secret and the subscription's auth secret.
    let mut key_info = b"WebPush: info\0".to_vec();
    key_info.extend_from_slice(ua_public);
    key_info.extend_from_slice(as_public.as_bytes());
    let mut ikm = [0u8; 32];
    Hkdf::<Sha256>::new(Some(auth), shared.raw_secret_bytes().as_slice())
        .expand(&key_info, &mut ikm)
        .map_err(|_| "hkdf".to_string())?;

    let prk = Hkdf::<Sha256>::new(Some(salt), &ikm);
    let mut cek = [0u8; 16];
    let mut nonce = [0u8; 12];
    prk.expand(b"Content-Encoding: aes128gcm\0", &mut cek)
        .map_err(|_| "hkdf".to_string())?;
    prk.expand(b"Content-Encoding: nonce\0", &mut nonce)
        .map_err(|_| "hkdf".to_string())?;

    // One record: the payload and the final-record delimiter.
    let mut plain = payload.to_vec();
    plain.push(2);
    let cipher = Aes128Gcm::new_from_slice(&cek).map_err(|_| "aes key".to_string())?;
    let sealed = cipher
        .encrypt(Nonce::from_slice(&nonce), plain.as_slice())
        .map_err(|_| "encrypt".to_string())?;

    let mut body = salt.to_vec();
    body.extend_from_slice(&4096u32.to_be_bytes());
    body.push(as_public.as_bytes().len() as u8);
    body.extend_from_slice(as_public.as_bytes());
    body.extend_from_slice(&sealed);
    Ok(body)
}

/// The VAPID `Authorization` header for a push service (its origin is the JWT audience).
pub fn vapid_header(
    key: &SigningKey,
    public: &str,
    endpoint: &str,
    subject: &str,
) -> Result<String, String> {
    let url = reqwest::Url::parse(endpoint).map_err(|e| format!("endpoint: {e}"))?;
    let aud = url.origin().ascii_serialization();
    let header = B64.encode(br#"{"typ":"JWT","alg":"ES256"}"#);
    let claims = B64.encode(
        serde_json::json!({"aud": aud, "exp": db::now() + 12 * 3600, "sub": subject}).to_string(),
    );
    let signing_input = format!("{header}.{claims}");
    let sig: Signature = key.sign(signing_input.as_bytes());
    Ok(format!(
        "vapid t={signing_input}.{}, k={public}",
        B64.encode(sig.to_bytes())
    ))
}

/// The browsers' push services. The endpoint comes from the browser, so anything else is
/// refused: the portal never posts to a host a volunteer picked.
const PUSH_HOSTS: [&str; 4] = [
    "fcm.googleapis.com",
    "push.services.mozilla.com",
    "push.apple.com",
    "notify.windows.com",
];

/// A push endpoint we'll send to: https on a browser push service, of sane length (loopback
/// http in tests).
pub fn valid_endpoint(e: &str) -> bool {
    if e.len() > 1000 {
        return false;
    }
    if cfg!(test) && e.starts_with("http://127.0.0.1:") {
        return true;
    }
    let Ok(u) = reqwest::Url::parse(e) else {
        return false;
    };
    u.scheme() == "https"
        && u.port().is_none()
        && u.host_str().is_some_and(|h| {
            PUSH_HOSTS
                .iter()
                .any(|p| h == *p || h.ends_with(&format!(".{p}")))
        })
}

/// Sends `payload` to every browser a volunteer subscribed; drops subscriptions the push
/// service says are gone. Returns how many were delivered.
pub async fn notify(
    subs: Vec<db::PushSub>,
    key: &SigningKey,
    public: &str,
    subject: &str,
    payload: &str,
) -> (usize, Vec<String>) {
    let client = reqwest::Client::builder()
        .timeout(std::time::Duration::from_secs(15))
        .build()
        .unwrap_or_default();
    let mut sent = 0;
    let mut gone = Vec::new();
    for s in subs {
        let (Ok(ua), Ok(auth)) = (B64.decode(&s.p256dh), B64.decode(&s.auth)) else {
            gone.push(s.endpoint);
            continue;
        };
        let mut salt = [0u8; 16];
        rand::RngCore::fill_bytes(&mut rand::rngs::OsRng, &mut salt);
        let eph = SecretKey::random(&mut rand::rngs::OsRng);
        let (Ok(body), Ok(auth_header)) = (
            encrypt_with(payload.as_bytes(), &ua, &auth, &eph, &salt),
            vapid_header(key, public, &s.endpoint, subject),
        ) else {
            gone.push(s.endpoint);
            continue;
        };
        let r = client
            .post(&s.endpoint)
            .header("Authorization", auth_header)
            .header("Content-Encoding", "aes128gcm")
            .header("Content-Type", "application/octet-stream")
            .header("TTL", "86400")
            .header("Urgency", "high")
            .body(body)
            .send()
            .await;
        match r {
            Ok(r) if r.status().is_success() => sent += 1,
            Ok(r) if r.status().as_u16() == 404 || r.status().as_u16() == 410 => {
                gone.push(s.endpoint)
            }
            _ => {}
        }
    }
    (sent, gone)
}

#[cfg(test)]
mod tests {
    use super::*;
    use p256::ecdsa::signature::Verifier;
    use p256::ecdsa::VerifyingKey;

    fn b(s: &str) -> Vec<u8> {
        B64.decode(s).unwrap()
    }

    /// RFC 8291, Appendix A: the worked example, byte for byte.
    #[test]
    fn encryption_matches_the_rfc_example() {
        let as_secret =
            SecretKey::from_slice(&b("yfWPiYE-n46HLnH0KqZOF1fJJU3MYrct3AELtAQ-oRw")).unwrap();
        let ua_public = b("BCVxsr7N_eNgVRqvHtD0zTZsEc6-VV-JvLexhqUzORcxaOzi6-AYWXvTBHm4bjyPjs7Vd8pZGH6SRpkNtoIAiw4");
        let auth = b("BTBZMqHH6r4Tts7J_aSIgg");
        let salt: [u8; 16] = b("DGv6ra1nlYgDCS1FRnbzlw").try_into().unwrap();
        let body = encrypt_with(
            b"When I grow up, I want to be a watermelon",
            &ua_public,
            &auth,
            &as_secret,
            &salt,
        )
        .unwrap();
        assert_eq!(
            B64.encode(body),
            "DGv6ra1nlYgDCS1FRnbzlwAAEABBBP4z9KsN6nGRTbVYI_c7VJSPQTBtkgcy27mlmlMoZIIgDll6e3vCYLocInmYWAmS6TlzAC8wEqKK6PBru3jl7A_yl95bQpu6cVPTpK4Mqgkf1CXztLVBSt2Ks3oZwbuwXPXLWyouBWLVWGNWQexSgSxsj_Qulcy4a-fN"
        );
    }

    #[test]
    fn the_vapid_token_verifies_with_the_public_key() {
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        let (key, public) = vapid(&c).unwrap();
        let (_, again) = vapid(&c).unwrap();
        assert_eq!(public, again, "the key pair is kept");
        let h = vapid_header(
            &key,
            &public,
            "https://push.example.net/abc/def",
            "https://fixtures.example",
        )
        .unwrap();
        let t = h
            .strip_prefix("vapid t=")
            .unwrap()
            .split(", k=")
            .next()
            .unwrap();
        let (input, sig) = t.rsplit_once('.').unwrap();
        let claims: serde_json::Value =
            serde_json::from_slice(&b(input.split('.').nth(1).unwrap())).unwrap();
        assert_eq!(claims["aud"], "https://push.example.net");
        let vk = VerifyingKey::from_sec1_bytes(&b(&public)).unwrap();
        vk.verify(input.as_bytes(), &Signature::from_slice(&b(sig)).unwrap())
            .unwrap();
    }

    #[test]
    fn only_https_endpoints() {
        assert!(valid_endpoint("https://fcm.googleapis.com/fcm/send/abc"));
        assert!(valid_endpoint(
            "https://updates.push.services.mozilla.com/wpush/v2/abc"
        ));
        assert!(valid_endpoint("https://web.push.apple.com/QGx"));
        assert!(!valid_endpoint("http://evil.example/x"));
        assert!(!valid_endpoint("https://evil.example/fcm.googleapis.com"));
        assert!(!valid_endpoint("https://fcm.googleapis.com.evil.example/x"));
        assert!(!valid_endpoint("https://fcm.googleapis.com:8443/x"));
        assert!(!valid_endpoint(
            "https://ray-aurora.tail2663b7.ts.net/admin/x"
        ));
        assert!(!valid_endpoint("file:///etc/passwd"));
        assert!(!valid_endpoint(&format!(
            "https://a.b/{}",
            "x".repeat(1000)
        )));
    }
}
