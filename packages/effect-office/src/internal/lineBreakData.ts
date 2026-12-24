/**
 * The line breaking classes of Unicode 17 (UAX #14), as runs of characters that share one.
 *
 * Each run is how many characters come after its first, in hexadecimal, and the letter of its class.
 * Classes that no longer matter are resolved, and a `+` marks wide characters of East Asia.
 *
 * @internal
 */
export const lineClasses: Readonly<Record<string, string>> = {
  "A": "CM",
  "B": "BA",
  "C": "LF",
  "D": "BK",
  "E": "CR",
  "F": "SP",
  "G": "EX",
  "H": "QU",
  "I": "AL",
  "J": "PR",
  "K": "PO",
  "L": "OP",
  "M": "CP",
  "N": "IS",
  "O": "HY",
  "P": "SY",
  "Q": "NU",
  "R": "CL",
  "S": "NL",
  "T": "GL",
  "U": "QI",
  "V": "BB",
  "W": "QF",
  "X": "HH",
  "Y": "HL",
  "Z": "SA",
  "g": "SM",
  "h": "JL+",
  "i": "JV",
  "j": "JT",
  "k": "NS",
  "l": "AK",
  "m": "VI",
  "n": "AS",
  "o": "ID",
  "p": "VF",
  "q": "ZW",
  "r": "ZWJ",
  "s": "B2",
  "t": "IN",
  "u": "WJ",
  "v": "PR+",
  "w": "ID+",
  "x": "OP+",
  "y": "CL+",
  "z": "AL+",
  "!": "DC",
  "#": "EB",
  "$": "EB+",
  "%": "BA+",
  "&": "NS+",
  "(": "CM+",
  ")": "H2+",
  "*": "H3+",
  "+": "EX+",
  ",": "IN+",
  "-": "PO+",
  ".": "CB",
  "/": "AP",
  ":": "GL+",
  ";": "RI",
  "<": "EM+",
  "=": "XP"
}

export const lineClassRuns =
  "8ABC1DE11AFGHIJKIHLMIJNONP9Q1N2IG1aILJM1cILBRI5AS19ATLK2J4IUIB1IKJ1IV5IW2IL207IV2IV11IV1fI5bA6TcAdIN103I6AfeINX3" +
  "IJI2cAXAI1AI1AGA7I1aY3I3YcI5Q2I2K1N1IaAGA2G2aI14A9QK1Q2IA62IGI6AQI5A1I1AI3A1I9Q16IA1dI1aA5aIaAeI9Q20I8A3ING2IA1J" +
  "15I3AI8AI2AI4A2aI2A33I1Q4I8A29I17AQ20A35I2AI11AI6A9I1A1B9Q10I2A37IAI6A1I1A1I2A8IA9I1A1I9Q1I1K4IKIJ1IA1I2A37IAI4A" +
  "3I1A1I2A2IA13I9Q1A2IAaI2A37IAI7AI2AI2A13I1A1I9QIJ7I5AI2A37IAI6A1I1A1I2A6I2A9I1A1I9Q11IA3aI4A2I2AI3A8IAdI9Q8IJ5I4" +
  "A36IAI6AI2AI3A6I1AaI1A1I9Q6IV8I2AV36IAI6AI2AI3A6I1AaI1A1I9Q2IAbI3A36I1AI6AI2AI3A8IA9I1A1I9Q8IK6I2A45IA3I5AIAI7A5" +
  "I9Q1I1AcI2fZg1Z6g3IJ6Z7gI9Q1B24I1ZIZI4ZI17ZIZI9Zg1Z8gZ1I4ZIZI6gI9Q1I3Z20I3VI1VT1VBT4GTIG2I1A5I9Q9IBAIAIALRLR1A30" +
  "IdAB4AB1A4IaAI23AI1B5IA8I1VBV4I1T24I2aZ13gZ9Q1B3I5Z3g3Z2gZ2g1Z6g2Z3gcZbgZg9Q3g1Z5fI5fh47i57j15cI2AIB9dIX27eIB19I" +
  "LR4dI2B23I3A1bI2A1B1aI1A1dI1AbI33Z1fg1BkZBIBJZg1I9Q17I1G1BVI1GI2ATA9Q6aI1A21IA75IbA3IbA7I1G9Q1dZ1I4ZaI2bZ3I19Z5I" +
  "aQ2I1Z36I4A3I34Z9gI1cg1IA9Q5I9Q5IdZ1I2dA1IaAT13I4A2elfAm7lI1B9n1Bo3B9o8A8o2B2A1dIcA1I9Q5I25nbA1p2fI13A2I4B9Q5I9Q" +
  "23I1B4fI2AI14A3IA5IA1I2Ac5IcAT2dAT2A1fcIV1I6BT2BqAr1AXT1Xs2IUWL1UWLU3I2tB1D4AT7KIUWI1k5INLR2kbIBK3BI2Bu4I9AcILRd" +
  "ILR10I6JKJvbJK3JK1JKJKeJ20A11IK4IKbIJfaI1JdaIt17ILRLRdI1wcIxybdI3z2Iw1ow1d7I!2fI1zI3ofI1w1IoI2o#1ofI7zI2obIbz13I" +
  "o15Iw9I5z2IzcIz7I1z10I1w4o1w2o3Ioz2oIow2I1o1Io1I2o7Iw5Io1wowI1o#w1Iw6oz1I1o1$1#19Iz22IzIz3I2zIz2I5HI1Go2ILRLRLRL" +
  "RLRLRLR1eI2z17IzdIz4ILR1eILRLRLRLRLRfIB181ILRLRLRLRLRLRLRLRLRLRLR3eILRLR1fILR11cI1z32Iz3Iz198I2A6IG2BIGB6fIBdIA5" +
  "fI1fA1HUWUW2HUWHUW7BIXLB1IUW1IUWLRLRLRLR3BGI1BI1B4I1s2BIXBL7BIBI1B2I1GLMLMLMLMX21I19wI58wbId5w19Ifw%1y1w&1wxyxyx" +
  "yxyxy1wxyxyxyxy&x1y9w5(4w(4w1&1woI&w&w&w&w&18w&1ew&w&w&5w&5w1&1I1(3&w1&w&w&w&w&18w&1ew&w&w&5w&5w1&3w3&w4I2awI5dw" +
  "I55w8Iwf&1ewI27w7I1b6fw3fz5214w&476w2I36w36I1B10cIBGBfI9Q44I3AI9A1fI1A4fI1AI4B109IA2IA3IA16I4A3IAaIK3aI1V1G7I1A3" +
  "1I11A7I1B9Q5I11A9IV1IA9Q1bI7A1B16IcAbI1ch2I3A2elcAm5o2B3oIB9n3I1o4Zg9Z9Q4ZI28ndA8I2BA7B1A1I9n1Io2B1aZ2g31ZgZ2g1Z" +
  "1g4Z1gZgZ17I4ZaI4A1B2I1AebI7AB1A1I9Q5I)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1" +
  "a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1" +
  "a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1" +
  "a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1" +
  "a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1" +
  "a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1" +
  "a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1" +
  "a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1" +
  "a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1" +
  "a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1" +
  "a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1" +
  "a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1" +
  "a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1" +
  "a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1" +
  "a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*)1a*bI16i3I30j2103I1ffw1cIYA9YIcYI4YIYI1YI1YI9Y1ed" +
  "IRLbbIK2IfA2y1&1+xy,5ITATATA1TATATA1TA4wxyxyxyxyxyxyxyxy1wxy6wywyI1&1+wxyxyxy7wIwv-w92IuI+1wv-1wxy1wywyaw1&2w+1a" +
  "wxwy1cwxwywx1yx1y&w9&2cw1&1ew2I5w1I5w1I5w1I2w2I-v2w1vI6z9I2A.102I2Bf9IAe1IA94I4A23IB2fIBceI9Q3acIBc6IBe0I2AI1A4I" +
  "3A27I2A3IAfI7B8cI1A8I5Bt41I6B1e3I3A7I9Q5I9Q1eI4AX13bI1AX21IB28I5A45IaA30I3A79I2A1/32ldAm1B4o3I13o9nA1l1Al8IT2A2c" +
  "IaA1IQ3BA9IQ21I9Q5I2A23IdAI9Q3BI1A2bIAIV9I2A2fIdA3I1BIB3AI1A9QIVI2B4bIbA1BI1BIA1IA66IB34IbA4I9Q5I3AI7l1I1l1I15lI" +
  "6lI1lI4lI1AB6A1I1A1I1Am1In5IA4IB1n1l1A1I6A2I4AaI9nIn1InI1n23lIo8AIA1IAI3AI3Am/A2oI1o7I1A51I11A3I3BI9Q1B1IA50I13A" +
  "bI9Qd4I6A1I8AV1B1G2IeB3I1A51I10A1BcI9Q5IcV3dIcA7I9Q5I13Q1bI1aZ1Ieg3I9Q1Z2B7Ze4IeAa4I9Q15I6l1Il1I7lI1lI17l5AI1A1I" +
  "2Am/A/1A2B8I9n76I6A1I6AIVIA1bI9A27I6AI3AVI3BVIA8IaA2dIfA2BI2V1B5cI9V55I7A87I9Q34I7AI7AI4B9I9Q15IVG1fI15AIdA79I5A" +
  "2IAI1AI6AIA7I9Q2fI4AI1AI4A7I9Q35I9Qf5I11nB3A1B6I1A/AclI21l6A2I3Am1Bao9nA81I3K1dIB46fI4Bde2I2L2R23IR2ILRLReeIL1Rb" +
  "2IL6TLR2TLRLRA5IeA1177ILR1b2fI1dn11A9n925I9Q3I1B4fI9Q25I4AB39I6A2B9IBaI9Q213I1B9Q11cI1Bb5IAI36A6I3A4cI3&:aI1(1&2" +
  "w8I1affw1d5z28Iz1ew60I72w21fcI3zI6zI1zI122weI&1cI2&1I&dI3&7I18bw9a0I1AB3A104bI9Q205I2dA1I16A21dI4A2I15A1I6A1dI3A" +
  "93I2AbaI56z8I16z456I31Q1ffI36A3I31A7IAdIA1I3BfI4AIeA54fI6AI10A1I6AI1AI4A63IA9fI6A8I9Q163IA3cI3A9Q4IJ1ebI3A9Qf3I1" +
  "AI9Qe7IA1IA6I1A4IA1d9I6A6cI6A4I9Q3I1L34bIK2IK34eI3ow26o3#63ob#eo1#eo#dow#24o9#8dIz1I9z12I37#19;2wc#2bw3#8w6#1wd#" +
  "5w99#20wbo8wo45wo6w$dw7o1I1o14w1z4wz4w2$1w$1w$1#1o4wbo10w2ow2o2w4<3ewowo1$1wa$14w12$2w$3w2$w2$6w$w$dwzwzwz4w$3wz" +
  "w1z49w1ow6zfwdzcwbzbIo3wo17wbo1#3o$14o#3o1$cow2eo7I17o5Io49w2$2w4$25I2H2k3I22w$fw2$8w$4w5o$2o2w1o3w2#3wao1w2#3o8" +
  "w2#73I2o3I4o54I4o5#bw3#we#bI3=37I7=9I5=27I7=1dI1=bI3=1Id=8I26=bI$1w$7w7$5w$8w9$wo2$6wo2fw$3cw1$w1$w$10w2$wc$21w5" +
  "7I7#do1#cw2#aw2#34w2$w#w3#fw1#bw3#w8$6#efI9Q5I3fd#1Ifffdw1Ifffdwa0002IA1dI5fA7fIefA2fe0fI"
