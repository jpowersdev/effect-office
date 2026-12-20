import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Result from "effect/Result"
import * as Stream from "effect/Stream"
import * as Vcard from "../src/Vcard.ts"

it.effect("round-trips multiple contacts and preserves unknown properties", () =>
  Effect.gen(function*() {
    const raw = [
      "BEGIN:VCARD",
      "VERSION:4.0",
      "FN:Grace Hopper",
      "EMAIL;TYPE=work:grace@example.com",
      "X-COMPILER:COBOL",
      "END:VCARD",
      "BEGIN:VCARD",
      "VERSION:4.0",
      "FN:Draft",
      "END:VCARD"
    ].join("\r\n")

    const book = yield* Vcard.decodeString(raw)
    assert.deepStrictEqual(book.pipe(Vcard.contacts, Arr.map((c) => c.fullName)), ["Grace Hopper", "Draft"])

    const edited = book.pipe(
      Vcard.flatMap((node) =>
        node.fullName === "Draft"
          ? [
            Vcard.contact({
              fullName: "Ada Lovelace",
              givenName: "Ada",
              familyName: "Lovelace",
              organization: "Analytical Engine; Lab",
              emails: [{ value: "ada@example.com", type: "work" }],
              phones: ["+1-555-0199"],
              note: "Line 1\nLine 2"
            })
          ]
          : [node]
      )
    )
    const serialized = Vcard.encodeString(edited)
    assert.include(serialized, "X-COMPILER:COBOL")

    const reopened = yield* Vcard.decodeString(serialized)
    const people = Vcard.contacts(reopened)
    assert.deepStrictEqual(Arr.map(people, (c) => c.fullName), ["Grace Hopper", "Ada Lovelace"])
    assert.strictEqual(people[1]?.organization, "Analytical Engine; Lab")
    assert.strictEqual(people[1]?.note, "Line 1\nLine 2")
    assert.deepStrictEqual(people[1]?.emails, [{ value: "ada@example.com", type: "work" }])
  }))

it.effect("rejects non-vcard input", () =>
  Effect.gen(function*() {
    const error = yield* Effect.flip(Vcard.decodeString("BEGIN:VCALENDAR\r\nEND:VCALENDAR\r\n"))
    assert.strictEqual(error.reason._tag, "Unsupported")
  }))

it.effect("round-trips structured N, ADR, ORG units, PHOTO, BDAY, CATEGORIES, GEO, SOCIALPROFILE, and normalizes versions", () =>
  Effect.gen(function*() {
    const photoBytes = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x01, 0x02])
    const book = Vcard.empty.pipe(
      Vcard.append([
        Vcard.contact({
          fullName: "Dr. Ada Lovelace Jr.",
          name: { family: "Lovelace", given: "Ada", additional: "Augusta", prefix: "Dr.", suffix: "Jr." },
          organization: ["Analytical Engine", "Research"],
          addresses: [
            {
              street: "10 Downing St",
              city: "London",
              postalCode: "SW1A 2AA",
              country: "UK",
              type: "work"
            }
          ],
          photo: { bytes: photoBytes, mediaType: "image/png" },
          birthday: "18151210",
          categories: ["Engineering", "Math"],
          geo: { latitude: 51.5034, longitude: -0.1276 },
          socialProfiles: [{ url: "https://github.com/ada", type: "github" }],
          uid: "urn:uuid:ada-1",
          rev: "20260101T000000Z"
        })
      ])
    )
    const reopened = yield* book.pipe(Vcard.encodeString, Vcard.decodeString)
    const c = Vcard.contacts(reopened)[0]!
    assert.deepStrictEqual(c.name, {
      family: "Lovelace",
      given: "Ada",
      additional: "Augusta",
      prefix: "Dr.",
      suffix: "Jr."
    })
    assert.deepStrictEqual(c.orgUnits, ["Analytical Engine", "Research"])
    assert.deepStrictEqual(c.addresses, [
      { street: "10 Downing St", city: "London", postalCode: "SW1A 2AA", country: "UK", type: "work" }
    ])
    assert.isDefined(c.photo)
    assert.isTrue("bytes" in c.photo! && c.photo.mediaType === "image/png")
    if ("bytes" in c.photo!) assert.deepStrictEqual(c.photo.bytes, photoBytes)
    assert.strictEqual(c.birthday, "18151210")
    assert.deepStrictEqual(c.categories, ["Engineering", "Math"])
    assert.deepStrictEqual(c.geo, { latitude: 51.5034, longitude: -0.1276 })
    assert.deepStrictEqual(c.socialProfiles, [{ url: "https://github.com/ada", type: "github" }])
    assert.strictEqual(c.uid, "urn:uuid:ada-1")
    assert.strictEqual(c.rev, "20260101T000000Z")

    // Normalize legacy vCard 3.0 -> 4.0 and 4.0 -> 3.0
    const v3 = [
      "BEGIN:VCARD",
      "VERSION:3.0",
      "FN:Legacy User",
      "TEL;WORK;VOICE:+1-555-0100",
      "GEO:37.7749;-122.4194",
      "PHOTO;ENCODING=b;TYPE=PNG:iVBORwEC",
      "END:VCARD"
    ].join("\r\n")
    const legacy = yield* Vcard.decodeString(v3)
    const asV4 = Vcard.normalizeVersion(legacy, "4.0")
    const v4Str = Vcard.encodeString(asV4)
    assert.include(v4Str, "VERSION:4.0")
    assert.include(v4Str, "GEO:geo:37.7749,-122.4194")
    assert.include(v4Str, "PHOTO:data:image/png;base64,iVBORwEC")
    const asV3 = Vcard.normalizeVersion(asV4, "3.0")
    const v3Out = Vcard.encodeString(asV3)
    assert.include(v3Out, "VERSION:3.0")
    assert.include(v3Out, "GEO:37.7749;-122.4194")
    assert.include(v3Out, "PHOTO;ENCODING=b;TYPE=PNG:iVBORwEC")

    // vCard 2.1 bare BASE64 and media subtype parameters
    const v21 = yield* Vcard.decodeString(
      "BEGIN:VCARD\r\nVERSION:2.1\r\nFN:Bare Photo\r\nPHOTO;BASE64;PNG:iVBORwEC\r\nEND:VCARD\r\n"
    )
    const barePhoto = Vcard.contacts(v21)[0]?.photo
    assert.isDefined(barePhoto)
    assert.isTrue(barePhoto !== undefined && "bytes" in barePhoto && barePhoto.mediaType === "image/png")

    // PREF preservation across vCard 2.1, 3.0, and 4.0 normalization
    const prefV21 = yield* Vcard.decodeString(
      "BEGIN:VCARD\r\nVERSION:2.1\r\nFN:Pref User\r\nTEL;WORK;PREF:1234\r\nEND:VCARD\r\n"
    )
    const prefAsV3 = prefV21.pipe(Vcard.normalizeVersion("3.0"), Vcard.encodeString)
    assert.include(prefAsV3, "TEL;TYPE=work,pref:1234")
    const prefAsV4 = prefV21.pipe(Vcard.normalizeVersion("4.0"), Vcard.encodeString)
    assert.include(prefAsV4, "TEL;TYPE=work;PREF=1:1234")
    const decodedV3 = yield* Vcard.decodeString(prefAsV3)
    const prefV3ToV4 = decodedV3.pipe(Vcard.normalizeVersion("4.0"), Vcard.encodeString)
    assert.include(prefV3ToV4, "TEL;TYPE=work;PREF=1:1234")
    const decodedV4 = yield* Vcard.decodeString(prefAsV4)
    const prefV4ToV3 = decodedV4.pipe(Vcard.normalizeVersion("3.0"), Vcard.encodeString)
    assert.include(prefV4ToV3, "TEL;TYPE=work,pref:1234")

    // Grouped PHOTO/GEO metadata and PREF survive normalization; TYPE=work is not misread as MEDIATYPE
    const groupedV4 = yield* Vcard.decodeString([
      "BEGIN:VCARD",
      "VERSION:4.0",
      "FN:Grouped User",
      "item1.PHOTO;PREF=2;TYPE=work:https://example.com/a.jpg",
      "item1.X-ABLABEL:Staff",
      "item2.GEO;PREF=3:geo:1,2",
      "END:VCARD"
    ].join("\r\n"))
    const groupedNormV4 = groupedV4.pipe(Vcard.normalizeVersion("4.0"), Vcard.encodeString)
    assert.include(groupedNormV4, "item1.PHOTO;TYPE=work;PREF=2:https://example.com/a.jpg")
    assert.include(groupedNormV4, "item1.X-ABLABEL:Staff")
    assert.include(groupedNormV4, "item2.GEO;PREF=3:geo:1,2")
    assert.notInclude(groupedNormV4, "MEDIATYPE=work")

    // vCard 2.1 quoted-printable values decode on read (including PHOTO/GEO/URL/mixed UTF-8) and normalize cleanly
    const qpV21 = yield* Vcard.decodeString([
      "BEGIN:VCARD",
      "VERSION:2.1",
      "FN;CHARSET=UTF-8;ENCODING=QUOTED-PRINTABLE:J=C3=BCrgen =E4=B8=AD 中",
      "NOTE;QUOTED-PRINTABLE:a=20b",
      "URL;ENCODING=QUOTED-PRINTABLE:http://x.com/a,b;c=3D1",
      "PHOTO;VALUE=URL;ENCODING=QUOTED-PRINTABLE;TYPE=PNG:https://a.com/?x=3D1",
      "GEO;ENCODING=QUOTED-PRINTABLE:1=3B2",
      "BDAY;ENCODING=QUOTED-PRINTABLE:1990=2D01=2D01",
      "UID;ENCODING=QUOTED-PRINTABLE:id=3D1",
      "END:VCARD"
    ].join("\r\n"))
    const qpContact = Vcard.contacts(qpV21)[0]!
    assert.strictEqual(qpContact.fullName, "Jürgen 中 中")
    assert.strictEqual(qpContact.note, "a b")
    assert.strictEqual(qpContact.url, "http://x.com/a,b;c=1")
    assert.deepStrictEqual(qpContact.photo, { uri: "https://a.com/?x=1", mediaType: "image/png" })
    assert.deepStrictEqual(qpContact.geo, { latitude: 1, longitude: 2 })
    assert.strictEqual(qpContact.birthday, "1990-01-01")
    assert.strictEqual(qpContact.uid, "id=1")
    const qpAsV4 = qpV21.pipe(Vcard.normalizeVersion("4.0"), Vcard.encodeString)
    assert.include(qpAsV4, "FN:Jürgen 中 中")
    assert.include(qpAsV4, "NOTE:a b")
    assert.include(qpAsV4, "URL:http://x.com/a,b;c=1")
    assert.include(qpAsV4, "PHOTO;MEDIATYPE=image/png:https://a.com/?x=1")
    assert.include(qpAsV4, "GEO:geo:1,2")
    assert.notInclude(qpAsV4, "QUOTED-PRINTABLE")
    assert.notInclude(qpAsV4, "quoted-printable")
    assert.notInclude(qpAsV4, "CHARSET=")
    const qpAsV3 = qpV21.pipe(Vcard.normalizeVersion("3.0"), Vcard.encodeString)
    assert.include(qpAsV3, "PHOTO;VALUE=URI;TYPE=PNG:https://a.com/?x=1")
    assert.include(qpAsV3, "GEO:1;2")

    // Repeated TYPE= params on binary PHOTO resolve image subtype to canonical MIME type
    const multiTypePhoto = yield* Vcard.decodeString([
      "BEGIN:VCARD",
      "VERSION:3.0",
      "FN:Multi Type",
      "PHOTO;ENCODING=b;TYPE=work;TYPE=PNG:iVBORwEC",
      "END:VCARD"
    ].join("\r\n"))
    const multiPhoto = Vcard.contacts(multiTypePhoto)[0]?.photo
    assert.isTrue(multiPhoto !== undefined && "bytes" in multiPhoto && multiPhoto.mediaType === "image/png")

    // Decoded CR/LF in QP values cannot inject new content lines after normalization,
    // and folding never splits a QP =XX escape sequence across lines.
    const injectV21 = yield* Vcard.decodeString([
      "BEGIN:VCARD",
      "VERSION:2.1",
      "FN:Safe User",
      "X-DETAIL;ENCODING=QUOTED-PRINTABLE:Line=0D=0AEMAIL:other@example.org",
      "PHOTO;VALUE=URL;ENCODING=QUOTED-PRINTABLE:https://a.com/?x=3D1=0D=0AEMAIL:evil@example.org",
      "PHOTO;ENCODING=QUOTED-PRINTABLE:data:image/png=0D=0AEMAIL:dataevil@example.org;base64,iVBORwEC",
      "END:VCARD"
    ].join("\r\n"))
    const normalizedInject = injectV21.pipe(Vcard.normalizeVersion("4.0"), Vcard.encodeString)
    const reopenedInject = yield* Vcard.decodeString(normalizedInject)
    assert.deepStrictEqual(Vcard.contacts(reopenedInject)[0]?.emails, [])

    const qpBoundaryRaw = [
      "BEGIN:VCARD",
      "VERSION:2.1",
      "FN:Fold Test",
      `NOTE;ENCODING=QUOTED-PRINTABLE:${"A".repeat(43)}=C3=A9`,
      "END:VCARD"
    ].join("\r\n")
    const qpBoundaryCard = yield* Vcard.decodeString(qpBoundaryRaw)
    assert.strictEqual(Vcard.contacts(qpBoundaryCard)[0]?.note, `${"A".repeat(43)}é`)
    const qpBoundaryRoundTrip = yield* qpBoundaryCard.pipe(Vcard.encodeString, Vcard.decodeString)
    assert.strictEqual(Vcard.contacts(qpBoundaryRoundTrip)[0]?.note, `${"A".repeat(43)}é`)

    // Malformed literal '=' sitting just before a wide token at the 75-octet fold boundary still round-trips
    const qpLiteralEqRaw = [
      "BEGIN:VCARD",
      "VERSION:2.1",
      "FN:Fold Eq Test",
      `NOTE;ENCODING=QUOTED-PRINTABLE:${"a".repeat(42)}==41tail`,
      "END:VCARD"
    ].join("\r\n")
    const qpLiteralEqCard = yield* Vcard.decodeString(qpLiteralEqRaw)
    assert.strictEqual(Vcard.contacts(qpLiteralEqCard)[0]?.note, `${"a".repeat(42)}=Atail`)
    const qpLiteralEqRoundTrip = yield* qpLiteralEqCard.pipe(Vcard.encodeString, Vcard.decodeString)
    assert.strictEqual(Vcard.contacts(qpLiteralEqRoundTrip)[0]?.note, `${"a".repeat(42)}=Atail`)

    // Re-rendering parsed QP CR/LF fields through Vcard.append/renderContact cannot inject lines,
    // and uncommon image subtypes (e.g. image/jxl) survive 4.0 -> 3.0 -> 4.0 normalization.
    const parsedInject = Vcard.contacts(injectV21)[0]!
    const rebuiltBook = Vcard.empty.pipe(
      Vcard.append([
        Vcard.contact({
          fullName: parsedInject.fullName ?? "Safe",
          photo: parsedInject.photo,
          url: "http://x\r\nEVIL:1",
          uid: "u\r\nEVIL2:1",
          emails: [{ value: "a@b\r\nEVIL3:1" }]
        })
      ])
    )
    const rebuiltEncoded = Vcard.encodeString(rebuiltBook)
    assert.notInclude(rebuiltEncoded, "\r\nEVIL:")
    assert.notInclude(rebuiltEncoded, "\r\nEVIL2:")
    assert.notInclude(rebuiltEncoded, "\r\nEVIL3:")
    assert.notInclude(rebuiltEncoded, "\r\nEMAIL:dataevil@example.org")
    const rebuiltDecoded = yield* Vcard.decodeString(rebuiltEncoded)
    assert.strictEqual(Vcard.contacts(rebuiltDecoded)[0]?.emails.length, 1)

    const jxlCard = yield* Vcard.decodeString(
      "BEGIN:VCARD\r\nVERSION:4.0\r\nFN:JXL User\r\nPHOTO:data:image/jxl;base64,AQID\r\nEND:VCARD\r\n"
    )
    const jxlV3Str = jxlCard.pipe(Vcard.normalizeVersion("3.0"), Vcard.encodeString)
    assert.include(jxlV3Str, "TYPE=JXL")
    const jxlFromV3 = yield* Vcard.decodeString(jxlV3Str)
    const jxlPhoto = Vcard.contacts(jxlFromV3)[0]?.photo
    assert.isTrue(jxlPhoto !== undefined && "bytes" in jxlPhoto && jxlPhoto.mediaType === "image/jxl")

    // Custom X- contact classifications on PHOTO survive normalization, arbitrary +xml suffixes stay intact,
    // and embedded quotes in parameter values round-trip via RFC 6868.
    const customPhotoBook = yield* Vcard.decodeString([
      "BEGIN:VCARD",
      "VERSION:4.0",
      "FN:Custom Photo",
      "PHOTO;TYPE=X-PRIVATE;MEDIATYPE=image/jxl:https://example.org/p",
      "END:VCARD",
      "BEGIN:VCARD",
      "VERSION:4.0",
      "FN:No MediaType",
      "PHOTO;TYPE=X-PRIVATE:https://example.org/p2",
      "END:VCARD",
      "BEGIN:VCARD",
      "VERSION:4.0",
      "FN:Vendor XML",
      "PHOTO:data:image/vnd.example+xml;base64,AQID",
      "END:VCARD"
    ].join("\r\n"))
    const customNormV4 = customPhotoBook.pipe(Vcard.normalizeVersion("4.0"), Vcard.encodeString)
    assert.include(customNormV4, "PHOTO;MEDIATYPE=image/jxl;TYPE=x-private:https://example.org/p")
    assert.include(customNormV4, "PHOTO;TYPE=x-private:https://example.org/p2")
    assert.notInclude(customNormV4, "image/x-private")
    const vendorRoundTrip = yield* customPhotoBook.pipe(
      Vcard.normalizeVersion("3.0"),
      Vcard.encodeString,
      Vcard.decodeString
    )
    const vendorPhoto = Vcard.contacts(vendorRoundTrip)[2]?.photo
    assert.isTrue(
      vendorPhoto !== undefined && "bytes" in vendorPhoto && vendorPhoto.mediaType === "image/vnd.example+xml"
    )
    const quotedTypeBook = Vcard.empty.pipe(
      Vcard.append([Vcard.contact({ fullName: "Quote Type", emails: [{ value: "a@b", type: "5\" x" }] })])
    )
    const quotedTypeDecoded = yield* quotedTypeBook.pipe(Vcard.encodeString, Vcard.decodeString)
    assert.strictEqual(Vcard.contacts(quotedTypeDecoded)[0]?.emails[0]?.type, "5\" x")

    // Custom non-x- TYPE tokens on 4.0 PHOTO stay after the real image subtype on 4.0 -> 3.0 and round-trip cleanly
    const customTokenBook = yield* Vcard.decodeString([
      "BEGIN:VCARD",
      "VERSION:4.0",
      "FN:Profile Photo",
      "PHOTO;TYPE=profile:data:image/png;base64,AQID",
      "END:VCARD",
      "BEGIN:VCARD",
      "VERSION:4.0",
      "FN:Logo Photo",
      "PHOTO;TYPE=logo;MEDIATYPE=image/png:https://example.org/p",
      "END:VCARD",
      "BEGIN:VCARD",
      "VERSION:4.0",
      "FN:Case Dedupe",
      "PHOTO;TYPE=JPEG;MEDIATYPE=image/jpeg:https://example.org/j",
      "END:VCARD"
    ].join("\r\n"))
    const customTokenV3Str = customTokenBook.pipe(Vcard.normalizeVersion("3.0"), Vcard.encodeString)
    assert.include(customTokenV3Str, "PHOTO;ENCODING=b;TYPE=PNG,profile:AQID")
    assert.include(customTokenV3Str, "PHOTO;VALUE=URI;TYPE=PNG,logo:https://example.org/p")
    assert.include(customTokenV3Str, "PHOTO;VALUE=URI;TYPE=JPEG:https://example.org/j")
    assert.notInclude(customTokenV3Str, "TYPE=JPEG,jpeg")
    const customTokenV3 = yield* Vcard.decodeString(customTokenV3Str)
    const v3Contacts = Vcard.contacts(customTokenV3)
    assert.strictEqual(v3Contacts[0]?.photo?.mediaType, "image/png")
    assert.strictEqual(v3Contacts[1]?.photo?.mediaType, "image/png")
    const customTokenBackV4 = customTokenV3.pipe(Vcard.normalizeVersion("4.0"), Vcard.encodeString)
    assert.include(customTokenBackV4, "PHOTO;TYPE=profile:data:image/png;base64,AQID")
    assert.include(customTokenBackV4, "PHOTO;MEDIATYPE=image/png;TYPE=logo:https://example.org/p")

    // vCard 4.0 URI PHOTO without MEDIATYPE keeps custom TYPE classification and does not invent image/<type>
    const v4ClassifiedPhoto = yield* Vcard.decodeString([
      "BEGIN:VCARD",
      "VERSION:4.0",
      "FN:Classified Photo",
      "PHOTO;TYPE=profile:https://example.org/photo",
      "END:VCARD"
    ].join("\r\n"))
    assert.deepStrictEqual(Vcard.contacts(v4ClassifiedPhoto)[0]?.photo, { uri: "https://example.org/photo" })
    const v4ClassifiedNorm = v4ClassifiedPhoto.pipe(Vcard.normalizeVersion("4.0"), Vcard.encodeString)
    assert.include(v4ClassifiedNorm, "PHOTO;TYPE=profile:https://example.org/photo")
    assert.notInclude(v4ClassifiedNorm, "MEDIATYPE=image/profile")
  }))

it.effect("streams vCards via decodeStream, encodeStream, decodeChannel, and encodeChannel across tiny chunks", () =>
  Effect.gen(function*() {
    const items = Arr.makeBy(120, (i) =>
      Vcard.contact({
        fullName: `Contact Café ${i + 1}`,
        emails: [{ value: `user${i + 1}@example.com`, type: "work" }],
        note: `Long folded note for contact ${i + 1} with unicode — €${
          i + 1
        } and text that exceeds seventy-five octets easily.`
      }))

    // Encode via encodeChannel, split into tiny 7-byte chunks (splitting UTF-8 & CRLF), decode via decodeChannel
    const roundTripped = yield* Stream.fromIterable(items).pipe(
      Stream.pipeThroughChannel(Vcard.encodeChannel()),
      Stream.flatMap((chunk) => {
        const slices: Array<Uint8Array> = []
        for (let i = 0; i < chunk.length; i += 7) {
          slices.push(chunk.subarray(i, Math.min(i + 7, chunk.length)))
        }
        return Stream.fromIterable(slices)
      }),
      Stream.pipeThroughChannel(Vcard.decodeChannel()),
      Stream.runCollect
    )
    assert.strictEqual(roundTripped.length, 120)
    assert.strictEqual(roundTripped[0]?.fullName, "Contact Café 1")
    assert.strictEqual(roundTripped[119]?.fullName, "Contact Café 120")
    assert.strictEqual(roundTripped[119]?.emails[0]?.value, "user120@example.com")
    assert.include(roundTripped[119]?.note ?? "", "€120")

    // Empty stream yields 0 contacts
    const emptyOut = yield* Stream.empty.pipe(Vcard.decodeStream, Stream.runCollect)
    assert.strictEqual(emptyOut.length, 0)

    // Unclosed VCARD fails cleanly
    const unclosedRes = yield* Stream.make(new TextEncoder().encode("BEGIN:VCARD\r\nVERSION:4.0\r\nFN:Oops\r\n")).pipe(
      Vcard.decodeStream,
      Stream.runCollect,
      Effect.result
    )
    assert.isTrue(Result.isFailure(unclosedRes))
    if (Result.isFailure(unclosedRes)) assert.strictEqual(unclosedRes.failure.reason._tag, "Unsupported")

    // Unexpected line outside VCARD fails cleanly
    const strayRes = yield* Stream.make(new TextEncoder().encode("FN:Stray\r\n")).pipe(
      Vcard.decodeStream,
      Stream.runCollect,
      Effect.result
    )
    assert.isTrue(Result.isFailure(strayRes))

    // Round 1 regression checks:
    // - Nested vCard 2.1 AGENT, folded END:VCARD, QP split after CR with empty chunk, and chunk-independent take(1)
    const nestedRaw = [
      "BEGIN:VCARD",
      "VERSION:2.1",
      "FN:Outer",
      "AGENT:",
      "BEGIN:VCARD",
      "VERSION:2.1",
      "FN:Inner",
      "END:VCARD",
      "END:VCA",
      " RD"
    ].join("\r\n") + "\r\n"
    const nestedDecoded = yield* Stream.make(new TextEncoder().encode(nestedRaw)).pipe(
      Vcard.decodeStream,
      Stream.runCollect
    )
    assert.strictEqual(nestedDecoded.length, 1)
    assert.strictEqual(nestedDecoded[0]?.fullName, "Outer")

    // Valid card followed by bogus line in a single chunk still yields card 1 under Stream.take(1)
    const validThenBogus = new TextEncoder().encode(
      "BEGIN:VCARD\r\nVERSION:4.0\r\nFN:Good\r\nEND:VCARD\r\nbogus\r\n"
    )
    const takenOne = yield* Stream.make(validThenBogus).pipe(Vcard.decodeStream, Stream.take(1), Stream.runCollect)
    assert.strictEqual(takenOne.length, 1)
    assert.strictEqual(takenOne[0]?.fullName, "Good")

    // QP soft break split after CR with an intervening empty byte chunk
    const enc = new TextEncoder()
    const qpChunks = Stream.make(
      enc.encode("BEGIN:VCARD\r\nVERSION:2.1\r\nFN:QP\r\nNOTE;ENCODING=QUOTED-PRINTABLE:foo=\r"),
      new Uint8Array(0),
      enc.encode("\nbar\r\nEND:VCARD\r\n")
    )
    const qpDecoded = yield* qpChunks.pipe(Vcard.decodeStream, Stream.runCollect)
    assert.strictEqual(qpDecoded.length, 1)
    assert.strictEqual(qpDecoded[0]?.note, "foobar")

    // Round 2 regression checks:
    // - Completed END:VCARD emits immediately on open streams, before upstream errors, and before oversized trailing lines
    const oneCardBytes = enc.encode("BEGIN:VCARD\r\nVERSION:4.0\r\nFN:Live\r\nEND:VCARD\r\n")
    const openTaken = yield* Stream.concat(Stream.make(oneCardBytes), Stream.never).pipe(
      Vcard.decodeStream,
      Stream.take(1),
      Stream.runCollect
    )
    assert.strictEqual(openTaken.length, 1)
    assert.strictEqual(openTaken[0]?.fullName, "Live")

    const beforeErrTaken = yield* Stream.concat(Stream.make(oneCardBytes), Stream.fail("upstream-err")).pipe(
      Vcard.decodeStream,
      Stream.take(1),
      Stream.runCollect
    )
    assert.strictEqual(beforeErrTaken.length, 1)
    assert.strictEqual(beforeErrTaken[0]?.fullName, "Live")

    const beforeOverflowBytes = enc.encode(
      `BEGIN:VCARD\r\nVERSION:4.0\r\nFN:BeforeBig\r\nEND:VCARD\r\n${"X".repeat(16 * 1024 * 1024 + 16)}\r\n`
    )
    const beforeOverflowTaken = yield* Stream.make(beforeOverflowBytes).pipe(
      Vcard.decodeStream,
      Stream.take(1),
      Stream.runCollect
    )
    assert.strictEqual(beforeOverflowTaken.length, 1)
    assert.strictEqual(beforeOverflowTaken[0]?.fullName, "BeforeBig")

    // - Arbitrary deep BEGIN:X/END:X nesting is rejected cleanly without stack overflow
    const deepNested = [
      "BEGIN:VCARD",
      "VERSION:4.0",
      "FN:Deep",
      ...Arr.makeBy(100, () => "BEGIN:X"),
      ...Arr.makeBy(100, () => "END:X"),
      "END:VCARD"
    ].join("\r\n") + "\r\n"
    const deepStreamRes = yield* Stream.make(enc.encode(deepNested)).pipe(
      Vcard.decodeStream,
      Stream.runCollect,
      Effect.result
    )
    assert.isTrue(Result.isFailure(deepStreamRes))
    if (Result.isFailure(deepStreamRes)) assert.strictEqual(deepStreamRes.failure.reason._tag, "Unsupported")
    const deepBatchRes = yield* Vcard.decodeString(deepNested).pipe(Effect.result)
    assert.isTrue(Result.isFailure(deepBatchRes))
    if (Result.isFailure(deepBatchRes)) assert.strictEqual(deepBatchRes.failure.reason._tag, "Unsupported")

    // Round 3 regression checks:
    // - Large single-chunk batch (>130k vCards) does not overflow JS call stack in Stream.fromArrays
    const hugeBatchBytes = enc.encode("BEGIN:VCARD\r\nVERSION:4.0\r\nFN:a\r\nEND:VCARD\r\n".repeat(135_000))
    const hugeBatchFirst = yield* Stream.make(hugeBatchBytes).pipe(
      Vcard.decodeStream,
      Stream.take(1),
      Stream.runCollect
    )
    assert.strictEqual(hugeBatchFirst.length, 1)
    assert.strictEqual(hugeBatchFirst[0]?.fullName, "a")

    // - Deeply folded long line stays linear O(n) (4,000 × 70-char continuations)
    const foldedPayload = "a".repeat(70)
    const foldedCard = `BEGIN:VCARD\r\nVERSION:4.0\r\nFN:Fold\r\nNOTE:${foldedPayload}\r\n${
      ` ${foldedPayload}\r\n`.repeat(3_999)
    }END:VCARD\r\n`
    const foldedOut = yield* Stream.make(enc.encode(foldedCard)).pipe(Vcard.decodeStream, Stream.runCollect)
    assert.strictEqual(foldedOut.length, 1)
    assert.strictEqual(foldedOut[0]?.note?.length, 280_000)

    // - Long whitespace-padded END:VCARD still flushes immediately before an upstream error
    const paddedEndBytes = enc.encode(
      `BEGIN:VCARD\r\nVERSION:4.0\r\nFN:Padded\r\nEND:VCARD${" ".repeat(300)}\r\n`
    )
    const paddedTaken = yield* Stream.concat(Stream.make(paddedEndBytes), Stream.fail("upstream")).pipe(
      Vcard.decodeStream,
      Stream.take(1),
      Stream.runCollect
    )
    assert.strictEqual(paddedTaken.length, 1)
    assert.strictEqual(paddedTaken[0]?.fullName, "Padded")
  }))
