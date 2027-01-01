//! Whether a password is the one a sheet or workbook was protected with, of which its file has a hash only.

const ROUNDS: [u64; 80] = [
    0x428a_2f98_d728_ae22, 0x7137_4491_23ef_65cd, 0xb5c0_fbcf_ec4d_3b2f, 0xe9b5_dba5_8189_dbbc, 0x3956_c25b_f348_b538,
    0x59f1_11f1_b605_d019, 0x923f_82a4_af19_4f9b, 0xab1c_5ed5_da6d_8118, 0xd807_aa98_a303_0242, 0x1283_5b01_4570_6fbe,
    0x2431_85be_4ee4_b28c, 0x550c_7dc3_d5ff_b4e2, 0x72be_5d74_f27b_896f, 0x80de_b1fe_3b16_96b1, 0x9bdc_06a7_25c7_1235,
    0xc19b_f174_cf69_2694, 0xe49b_69c1_9ef1_4ad2, 0xefbe_4786_384f_25e3, 0x0fc1_9dc6_8b8c_d5b5, 0x240c_a1cc_77ac_9c65,
    0x2de9_2c6f_592b_0275, 0x4a74_84aa_6ea6_e483, 0x5cb0_a9dc_bd41_fbd4, 0x76f9_88da_8311_53b5, 0x983e_5152_ee66_dfab,
    0xa831_c66d_2db4_3210, 0xb003_27c8_98fb_213f, 0xbf59_7fc7_beef_0ee4, 0xc6e0_0bf3_3da8_8fc2, 0xd5a7_9147_930a_a725,
    0x06ca_6351_e003_826f, 0x1429_2967_0a0e_6e70, 0x27b7_0a85_46d2_2ffc, 0x2e1b_2138_5c26_c926, 0x4d2c_6dfc_5ac4_2aed,
    0x5338_0d13_9d95_b3df, 0x650a_7354_8baf_63de, 0x766a_0abb_3c77_b2a8, 0x81c2_c92e_47ed_aee6, 0x9272_2c85_1482_353b,
    0xa2bf_e8a1_4cf1_0364, 0xa81a_664b_bc42_3001, 0xc24b_8b70_d0f8_9791, 0xc76c_51a3_0654_be30, 0xd192_e819_d6ef_5218,
    0xd699_0624_5565_a910, 0xf40e_3585_5771_202a, 0x106a_a070_32bb_d1b8, 0x19a4_c116_b8d2_d0c8, 0x1e37_6c08_5141_ab53,
    0x2748_774c_df8e_eb99, 0x34b0_bcb5_e19b_48a8, 0x391c_0cb3_c5c9_5a63, 0x4ed8_aa4a_e341_8acb, 0x5b9c_ca4f_7763_e373,
    0x682e_6ff3_d6b2_b8a3, 0x748f_82ee_5def_b2fc, 0x78a5_636f_4317_2f60, 0x84c8_7814_a1f0_ab72, 0x8cc7_0208_1a64_39ec,
    0x90be_fffa_2363_1e28, 0xa450_6ceb_de82_bde9, 0xbef9_a3f7_b2c6_7915, 0xc671_78f2_e372_532b, 0xca27_3ece_ea26_619c,
    0xd186_b8c7_21c0_c207, 0xeada_7dd6_cde0_eb1e, 0xf57d_4f7f_ee6e_d178, 0x06f0_67aa_7217_6fba, 0x0a63_7dc5_a2c8_98a6,
    0x113f_9804_bef9_0dae, 0x1b71_0b35_131c_471b, 0x28db_77f5_2304_7d84, 0x32ca_ab7b_40c7_2493, 0x3c9e_be0a_15c9_bebc,
    0x431d_67c4_9c10_0d4c, 0x4cc5_d4be_cb3e_42b6, 0x597f_299c_fc65_7e2a, 0x5fcb_6fab_3ad6_faec, 0x6c44_198c_4a47_5817,
];
const START: [u64; 8] = [
    0x6a09_e667_f3bc_c908, 0xbb67_ae85_84ca_a73b, 0x3c6e_f372_fe94_f82b, 0xa54f_f53a_5f1d_36f1,
    0x510e_527f_ade6_82d1, 0x9b05_688c_2b3e_6c1f, 0x1f83_d9ab_fb41_bd6b, 0x5be0_cd19_137e_2179,
];

fn round(state: &mut [u64; 8], block: &[u8]) {
    let mut words = [0u64; 80];
    for (word, bytes) in words.iter_mut().zip(block.as_chunks::<8>().0) {
        *word = bytes.iter().fold(0, |word, byte| word << 8 | u64::from(*byte));
    }
    for i in 16..80 {
        let (a, b) = (words[i - 15], words[i - 2]);
        let a = a.rotate_right(1) ^ a.rotate_right(8) ^ (a >> 7);
        let b = b.rotate_right(19) ^ b.rotate_right(61) ^ (b >> 6);
        words[i] = words[i - 16].wrapping_add(a).wrapping_add(words[i - 7]).wrapping_add(b);
    }
    let [mut a, mut b, mut c, mut d, mut e, mut f, mut g, mut h] = *state;
    for (word, constant) in words.iter().zip(ROUNDS) {
        let sum = e.rotate_right(14) ^ e.rotate_right(18) ^ e.rotate_right(41);
        let one = h.wrapping_add(sum).wrapping_add((e & f) ^ (!e & g)).wrapping_add(constant).wrapping_add(*word);
        let sum = a.rotate_right(28) ^ a.rotate_right(34) ^ a.rotate_right(39);
        let two = sum.wrapping_add((a & b) ^ (a & c) ^ (b & c));
        (h, g, f, e, d, c, b, a) = (g, f, e, d.wrapping_add(one), c, b, a, one.wrapping_add(two));
    }
    for (held, new) in state.iter_mut().zip([a, b, c, d, e, f, g, h]) {
        *held = held.wrapping_add(new);
    }
}

/// SHA-512.
fn sha512(data: &[u8]) -> Vec<u8> {
    let mut padded = data.to_vec();
    padded.push(0x80);
    while padded.len() % 128 != 112 {
        padded.push(0);
    }
    padded.extend((data.len() as u128 * 8).to_be_bytes());
    let mut state = START;
    padded.as_chunks::<128>().0.iter().for_each(|block| round(&mut state, block));
    state.iter().flat_map(|word| word.to_be_bytes()).collect()
}

fn from_base64(text: &str) -> Option<Vec<u8>> {
    let mut bytes = Vec::new();
    let (mut held, mut bits) = (0u32, 0);
    for c in text.trim_end_matches('=').bytes() {
        let value = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/".iter().position(|known| *known == c)?;
        held = held << 6 | value as u32;
        bits += 6;
        if bits >= 8 {
            bits -= 8;
            bytes.push((held >> bits) as u8);
            held &= (1 << bits) - 1;
        }
    }
    Some(bytes)
}

/// The hash of files before Excel 2013.
fn old_hash(password: &str) -> u16 {
    let characters: Vec<u8> = password.chars().map(|c| u8::try_from(c).unwrap_or(b'?')).collect();
    let turned = characters.iter().rev().fold(0u16, |hash, c| {
        let hash = hash ^ u16::from(*c);
        (hash >> 14 & 1) | (hash << 1 & 0x7fff)
    });
    turned ^ characters.len() as u16 ^ 0xCE4B
}

/// Whether `password` is the one of which the file has the hash `saved`: the algorithm, the hash, the salt and the
/// number of rounds, parted by spaces, or the four digits an older Excel wrote. None for another algorithm.
pub(super) fn is_password(password: &str, saved: &str) -> Option<bool> {
    let fields: Vec<&str> = saved.split(' ').collect();
    match fields[..] {
        ["SHA-512", hash, salt, rounds] => {
            let rounds: u32 = rounds.parse().ok()?;
            let mut data = from_base64(salt)?;
            data.extend(password.encode_utf16().flat_map(u16::to_le_bytes));
            let mut found = sha512(&data);
            for at in 0..rounds {
                found.extend(at.to_le_bytes());
                found = sha512(&found);
            }
            Some(found == from_base64(hash)?)
        }
        // Characters outside Latin-1 depend on the computer that saved it.
        [hash] if password.is_ascii() => Some(u16::from_str_radix(hash, 16).ok()? == old_hash(password)),
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_password_is_the_saved_one_or_not() {
        let digits: String = sha512(b"abc").iter().take(8).map(|byte| format!("{byte:02x}")).collect();
        assert_eq!(digits, "ddaf35a193617aba");
        // As Excel saved it for "pw".
        let saved = "SHA-512 E2iug2nLzi+4jQafUg01NspTvj2TV1XVyLqJkWwBpNFxFP1kwWvUymOIj0jWLLHgOx9grxiwJITI2AZ2C70u9Q== y1P6kWcULv5qOiH8H+cVtg== 100000";
        assert_eq!(is_password("pw", saved), Some(true));
        assert_eq!(is_password("PW", saved), Some(false));
        assert_eq!(is_password("test", "CBEB"), Some(true));
        assert_eq!(is_password("Test", "CBEB"), Some(false));
        assert_eq!(is_password("pw", "SHA-1 x y 1"), None);
    }
}
