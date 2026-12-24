/**
 * Where Arabic fonts from before Unicode keep the characters, in the two layouts there were:
 * runs of a character, the code it has in the font, and how many more follow it.
 *
 * @internal
 */
export const simplifiedArabicCodes =
  "20>f120+2 25>f125 28>f128+3 2c>f15e 2d>f12d+2 30>f1b0+9 3a>f13a+1 3d>f13d 3f>f13f 5b>f15b+2 ab>f123 bb>f124 " +
  "d7>f126 f7>f127 60c>f12c 61b>f13b 61f>f13f 621>f1ad 622>f145 623>f143 624>f1bb 625>f147 626>f1ba 627>f141 " +
  "628>f14a 629>f1a9 62a>f14c 62b>f14e 62c>f151 62d>f154 62e>f157+3 632>f160 633>f162 634>f164 635>f166 " +
  "636>f168+2 639>f16e 63a>f172 640>f15f 641>f175 642>f178 643>f17a 644>f17c 645>f17e 646>f1e1 647>f1a4+1 " +
  "649>f1ac 64a>f1a8 64b>f1c7+1 64d>f1cb 64e>f1c4+1 650>f1ca 651>f1c9 652>f1c6 660>f130+9 66b>f15e 66c>f15e " +
  "200c>f10c+3 2018>f13c 2019>f13e fe81>f145+1 fe83>f143+1 fe85>f1bb fe86>f1bb fe87>f147+1 fe89>f1ba fe8a>f1af " +
  "fe8b>f1ae fe8c>f1ae fe8d>f141+1 fe8f>f14a fe90>f14a fe91>f149 fe92>f149 fe93>f1a9+1 fe95>f14c fe96>f14c " +
  "fe97>f14b fe98>f14b fe99>f14e fe9a>f14e fe9b>f14d fe9c>f14d fe9d>f151 fe9e>f150 fe9f>f14f fea0>f14f " +
  "fea1>f154 fea2>f153 fea3>f152 fea4>f152 fea5>f157 fea6>f156 fea7>f155 fea8>f155 fea9>f158 feaa>f158+1 " +
  "feac>f159+1 feae>f15a feaf>f160 feb0>f160 feb1>f162 feb2>f162 feb3>f161 feb4>f161 feb5>f164 feb6>f164 " +
  "feb7>f163 feb8>f163 feb9>f166 feba>f166 febb>f165 febc>f165 febd>f168 febe>f168 febf>f167 fec0>f167 " +
  "fec1>f169 fec2>f169 fec3>f169 fec4>f169+1 fec6>f16a fec7>f16a fec8>f16a fec9>f16e feca>f16d fecb>f16b+1 " +
  "fecd>f172 fece>f171 fecf>f16f+1 fed1>f175 fed2>f175 fed3>f173+1 fed5>f178 fed6>f178 fed7>f176+1 fed9>f17a " +
  "feda>f17a fedb>f179 fedc>f179 fedd>f17c fede>f17c fedf>f17b fee0>f17b fee1>f17e fee2>f17e fee3>f17d " +
  "fee4>f17d fee5>f1e1 fee6>f1e1 fee7>f17f fee8>f17f fee9>f1a4 feea>f1a3 feeb>f1a1+1 feed>f1a5 feee>f1a5 " +
  "feef>f1ac fef0>f1ab fef1>f1a8 fef2>f1a7 fef3>f1a6 fef4>f1a6 fef5>f1c0+1 fef7>f1be+1 fef9>f1c2+1 fefb>f1bd " +
  "fefc>f1bc"

export const traditionalArabicCodes =
  "20>f220+2 25>f225 28>f228+3 2c>f25e 2d>f22d+2 3a>f23a+1 3d>f23d 3f>f23f 5b>f25b 5d>f25d ab>f223 bb>f224 " +
  "d7>f226 f7>f227 60c>f22c 61b>f23b 61f>f23f 621>f2d5 622>f245 623>f243 624>f2da 625>f247 626>f2d9 627>f241 " +
  "628>f24c 629>f2d1 62a>f250 62b>f254 62c>f258 62d>f260 62e>f264+1 630>f267 631>f269 632>f26b 633>f270 " +
  "634>f274 635>f278 636>f27e 637>f2a2+1 639>f2aa 63a>f2ae 640>f25f 641>f2b2 642>f2b6 643>f2ba 644>f2be " +
  "645>f2c2 646>f2c6 647>f2ca+1 649>f2d4 64a>f2d0 64b>f2e7+1 64d>f2eb 64e>f2e4+1 650>f2ea 651>f2e9 652>f2e6 " +
  "660>f230+9 66b>f25e 66c>f25e 200c>f20c+3 201c>f23c 201d>f23e fc08>f202 fc0a>f21d fc0e>f203 fc10>f21e " +
  "fc12>f204 fc32>f29f fc3f>f212+2 fc42>f205 fc43>f295 fc44>f21c fc4e>f206 fc50>f21f fc5e>f2ef fc60>f2ec+1 " +
  "fc62>f2f0 fc6a>f215 fc6d>f292 fc70>f216 fc73>f293 fc91>f217 fc94>f294 fc9c>f280+2 fc9f>f296 fca1>f283+2 " +
  "fca4>f297 fca8>f29a fcaa>f29b fcac>f29c fcb0>f218 fcc9>f286+2 fccc>f29d fccd>f21a fcce>f289+2 fcd1>f29e " +
  "fcd2>f28d+1 fcd5>f298 fcda>f28f+2 fcdd>f299 fd30>f219 fd3e>f27b fd3f>f27d fd88>f210 fe81>f245+1 fe83>f243+1 " +
  "fe85>f2da+1 fe87>f247+1 fe89>f2d9 fe8a>f2d8 fe8b>f2d6+1 fe8d>f241+1 fe8f>f24c fe90>f24b fe91>f249+1 " +
  "fe93>f2d1+1 fe95>f250 fe96>f24f fe97>f24d+1 fe99>f254 fe9a>f253 fe9b>f251+1 fe9d>f258 fe9e>f257 fe9f>f255+1 " +
  "fea1>f260 fea2>f25c fea3>f259+1 fea5>f264 fea6>f263 fea7>f261+1 fea9>f265+7 feb1>f270 feb2>f26f feb3>f26d+1 " +
  "feb5>f274 feb6>f273 feb7>f271+1 feb9>f278 feba>f277 febb>f275+1 febd>f27e febe>f27c febf>f279+1 fec1>f2a2 " +
  "fec2>f2a1 fec3>f27f fec4>f2f1 fec5>f2a6 fec6>f2a5 fec7>f2a3+1 fec9>f2aa feca>f2a9 fecb>f2a7+1 fecd>f2ae " +
  "fece>f2ad fecf>f2ab+1 fed1>f2b2 fed2>f2b1 fed3>f2af+1 fed5>f2b6 fed6>f2b5 fed7>f2b3+1 fed9>f2ba feda>f2b9 " +
  "fedb>f2b7+1 fedd>f2be fede>f2bd fedf>f2bb+1 fee1>f2c2 fee2>f2c1 fee3>f2bf+1 fee5>f2c6 fee6>f2c5 fee7>f2c3+1 " +
  "fee9>f2ca feea>f2c9 feeb>f2c7+1 feed>f2cb+1 feef>f2d4 fef0>f2d3 fef1>f2d0 fef2>f2cf fef3>f2cd+1 fef5>f2e0+1 " +
  "fef7>f2de+1 fef9>f2e2+1 fefb>f2dc+1"
