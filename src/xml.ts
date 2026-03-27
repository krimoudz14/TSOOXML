export type XmlPrimitive = string | number | boolean;

export interface XmlNode {
  readonly name: string;
  readonly attributes?: Record<string, XmlPrimitive | undefined>;
  readonly children?: Array<XmlNode | XmlPrimitive>;
}

export function xml(
  name: string,
  attributes?: Record<string, XmlPrimitive | undefined>,
  children?: Array<XmlNode | XmlPrimitive>,
): XmlNode {
  return {
    name,
    ...(attributes ? { attributes } : {}),
    ...(children ? { children } : {}),
  };
}

export function renderXmlDocument(root: XmlNode): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${renderXmlNode(root)}`;
}

function renderXmlNode(node: XmlNode): string {
  const attributes = renderAttributes(node.attributes);
  const children = node.children ?? [];

  if (children.length === 0) {
    return `<${node.name}${attributes}/>`;
  }

  return `<${node.name}${attributes}>${children.map(renderXmlChild).join("")}</${node.name}>`;
}

function renderXmlChild(child: XmlNode | XmlPrimitive): string {
  if (typeof child === "object") {
    return renderXmlNode(child);
  }

  return escapeXml(String(child));
}

function renderAttributes(attributes?: Record<string, XmlPrimitive | undefined>): string {
  if (!attributes) {
    return "";
  }

  return Object.entries(attributes)
    .filter(([, value]) => value !== undefined)
    .map(([key, value]) => ` ${key}="${escapeXmlAttribute(String(value))}"`)
    .join("");
}

function escapeXml(value: string): string {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;");
}

function escapeXmlAttribute(value: string): string {
  return escapeXml(value).replaceAll('"', "&quot;").replaceAll("'", "&apos;");
}
