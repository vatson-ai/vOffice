// The ECMA-376 schemas, fetched at run time into a local cache.
//
// Ecma publishes the Office Open XML standard and its XML schemas free of
// charge, but the download carries no explicit licence for redistributing the
// schema files, so this repository does not vendor them. The first run
// downloads the two ECMA-376 5th edition archives (Part 2, Open Packaging
// Conventions, and Part 4, Transitional schemas), checks their SHA-256, and
// unpacks the XSD files into the cache. Later runs use the cache only.
//
// Two small schemas of our own complete the set: the `xml:` attributes the
// ECMA schemas import without a location, and the Dublin Core elements the
// core properties part uses (the OPC schema points at a network location).

import { createHash } from "node:crypto";
import { existsSync } from "node:fs";
import { mkdir, readdir, readFile, rename, rm, writeFile } from "node:fs/promises";
import { homedir } from "node:os";
import { join } from "node:path";

import JSZip from "jszip";

const ARCHIVES = [
  {
    url: "https://ecma-international.org/wp-content/uploads/ECMA-376-4_5th_edition_december_2016.zip",
    sha256: "bd25da1109f73762356596918bf5ff8b74a1331642dba5f1c1d1dfc6bed34ecd",
    inner: "OfficeOpenXML-XMLSchema-Transitional.zip",
  },
  {
    url: "https://ecma-international.org/wp-content/uploads/ECMA-376-2_5th_edition_december_2021.zip",
    sha256: "1d489dc491168ea1f9e9a59063acc8dd5f02b4ad1d21aa7ec19ba9a58d020c70",
    inner: "OpenPackagingConventions-XMLSchema.zip",
  },
];

const XML_XSD = `<?xml version="1.0" encoding="utf-8"?>
<xsd:schema xmlns:xsd="http://www.w3.org/2001/XMLSchema" targetNamespace="http://www.w3.org/XML/1998/namespace">
  <xsd:attribute name="lang" type="xsd:language"/>
  <xsd:attribute name="space">
    <xsd:simpleType>
      <xsd:restriction base="xsd:NCName">
        <xsd:enumeration value="default"/>
        <xsd:enumeration value="preserve"/>
      </xsd:restriction>
    </xsd:simpleType>
  </xsd:attribute>
</xsd:schema>
`;

const DC_XSD = `<?xml version="1.0" encoding="utf-8"?>
<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema" targetNamespace="http://purl.org/dc/elements/1.1/" elementFormDefault="qualified">
  <xs:element name="title" type="xs:string"/>
  <xs:element name="creator" type="xs:string"/>
  <xs:element name="subject" type="xs:string"/>
  <xs:element name="description" type="xs:string"/>
  <xs:element name="identifier" type="xs:string"/>
  <xs:element name="language" type="xs:string"/>
</xs:schema>
`;

// OPC Part 2 requires xsi:type="dcterms:W3CDTF" on created and modified.
const DCTERMS_XSD = `<?xml version="1.0" encoding="utf-8"?>
<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns="http://purl.org/dc/terms/" targetNamespace="http://purl.org/dc/terms/" elementFormDefault="qualified">
  <xs:simpleType name="W3CDTF">
    <xs:restriction base="xs:string">
      <xs:pattern value="\\d{4}(-\\d{2}(-\\d{2}(T\\d{2}:\\d{2}(:\\d{2}(\\.\\d+)?)?(Z|[+\\-]\\d{2}:\\d{2}))?)?)?"/>
    </xs:restriction>
  </xs:simpleType>
  <xs:element name="created" type="xs:string"/>
  <xs:element name="modified" type="xs:string"/>
</xs:schema>
`;

export function defaultCacheDir(): string {
  return process.env.OOXML_SCHEMA_CACHE ?? join(process.env.XDG_CACHE_HOME ?? join(homedir(), ".cache"), "office-ooxml-check", "ecma-376-5th");
}

/** The cache folder with every XSD in it, downloading on the first call. */
export async function ensureSchemas(cacheDir = defaultCacheDir()): Promise<string> {
  const marker = join(cacheDir, ".complete");
  if (existsSync(marker)) return cacheDir;
  const tmp = `${cacheDir}.tmp-${process.pid}`;
  await rm(tmp, { recursive: true, force: true });
  await mkdir(tmp, { recursive: true });
  for (const archive of ARCHIVES) {
    const res = await fetch(archive.url);
    if (!res.ok) throw new Error(`Could not download ${archive.url}: HTTP ${res.status}`);
    const bytes = new Uint8Array(await res.arrayBuffer());
    const sum = createHash("sha256").update(bytes).digest("hex");
    if (sum !== archive.sha256) throw new Error(`${archive.url} has SHA-256 ${sum}, expected ${archive.sha256}`);
    const outer = await JSZip.loadAsync(bytes);
    const innerFile = outer.file(archive.inner);
    if (!innerFile) throw new Error(`${archive.inner} missing in ${archive.url}`);
    const inner = await JSZip.loadAsync(await innerFile.async("uint8array"));
    for (const [name, file] of Object.entries(inner.files)) {
      if (file.dir || !name.endsWith(".xsd")) continue;
      let text = await file.async("string");
      // Point the location-less imports at our local schemas.
      text = text
        .replace(/<(xsd?):import namespace="http:\/\/www\.w3\.org\/XML\/1998\/namespace"\s*\/>/g, '<$1:import namespace="http://www.w3.org/XML/1998/namespace" schemaLocation="xml.xsd"/>')
        .replace(/<xs:import id="xml" namespace="http:\/\/www\.w3\.org\/XML\/1998\/namespace"\s*\/>/g, '<xs:import namespace="http://www.w3.org/XML/1998/namespace" schemaLocation="xml.xsd"/>')
        .replace(/schemaLocation="http:\/\/dublincore\.org\/schemas\/xmls\/qdc\/2003\/04\/02\/dc\.xsd"/, 'schemaLocation="dc.xsd"')
        .replace(/schemaLocation="http:\/\/dublincore\.org\/schemas\/xmls\/qdc\/2003\/04\/02\/dcterms\.xsd"/, 'schemaLocation="dcterms.xsd"');
      await writeFile(join(tmp, name.split("/").pop()!), text);
    }
  }
  await writeFile(join(tmp, "xml.xsd"), XML_XSD);
  await writeFile(join(tmp, "dc.xsd"), DC_XSD);
  await writeFile(join(tmp, "dcterms.xsd"), DCTERMS_XSD);
  await writeFile(join(tmp, ".complete"), new Date().toISOString());
  await rm(cacheDir, { recursive: true, force: true });
  await mkdir(join(cacheDir, ".."), { recursive: true });
  await rename(tmp, cacheDir);
  return cacheDir;
}

/** Every target namespace the cached schemas declare: the namespaces the validator understands. */
export async function schemaNamespaces(cacheDir: string): Promise<Set<string>> {
  const out = new Set<string>();
  for (const name of await readdir(cacheDir)) {
    if (!name.endsWith(".xsd")) continue;
    const text = await readFile(join(cacheDir, name), "utf8");
    const m = /targetNamespace="([^"]+)"/.exec(text);
    if (m) out.add(m[1]!);
  }
  return out;
}
