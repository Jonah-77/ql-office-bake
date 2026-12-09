//! A small namespace-aware XML DOM built on `quick-xml`.
//!
//! Why not a ready-made DOM crate: the OOXML packages we touch are large and
//! must round-trip with as little churn as possible. Word and Excel both accept
//! rewritten XML, but keeping attribute order, self-closing forms and text nodes
//! intact keeps the diff small and makes the output easy to inspect.

use std::collections::HashMap;

use anyhow::{anyhow, Result};
use quick_xml::events::{BytesStart, Event};
use quick_xml::Reader;

pub const NS_A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
pub const NS_PIC: &str = "http://schemas.openxmlformats.org/drawingml/2006/picture";
pub const NS_R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub const NS_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
pub const NS_WP: &str = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
pub const NS_S: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

pub const REL_TYPE_IMAGE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

#[derive(Debug, Clone)]
pub struct Attr {
    pub prefix: Option<String>,
    pub local: String,
    pub ns: Option<String>,
    pub value: String,
}

impl Attr {
    fn qualified(&self) -> String {
        match &self.prefix {
            Some(prefix) => format!("{}:{}", prefix, self.local),
            None => self.local.clone(),
        }
    }
}

#[derive(Debug)]
pub struct ElementData {
    pub prefix: Option<String>,
    pub local: String,
    pub ns: Option<String>,
    pub attrs: Vec<Attr>,
    pub children: Vec<usize>,
    pub self_closed: bool,
}

#[derive(Debug)]
pub enum Kind {
    Element(ElementData),
    Text(String),
    /// Markup kept verbatim: comments, processing instructions, doctypes, CDATA.
    Raw(String),
}

#[derive(Debug)]
pub struct NodeData {
    pub parent: Option<usize>,
    pub kind: Kind,
}

#[derive(Debug)]
pub struct Document {
    pub nodes: Vec<NodeData>,
    pub root: Option<usize>,
    pub decl: Option<String>,
}

impl Document {
    pub fn parse(xml: &str) -> Result<Document> {
        let source = xml.trim_start_matches('\u{feff}');
        let mut reader = Reader::from_str(source);
        reader.config_mut().trim_text(false);

        let mut doc = Document {
            nodes: Vec::new(),
            root: None,
            decl: None,
        };

        let mut stack: Vec<usize> = Vec::new();
        let mut scopes: Vec<HashMap<String, String>> = vec![HashMap::new()];

        loop {
            match reader.read_event() {
                Ok(Event::Decl(decl)) => {
                    doc.decl = Some(decl.as_ref().to_owned());
                }
                Ok(Event::Start(start)) => {
                    let (idx, scope) = doc.open_element(&start, &stack, scopes.last())?;
                    scopes.push(scope);
                    stack.push(idx);
                }
                Ok(Event::Empty(start)) => {
                    let (idx, _) = doc.open_element(&start, &stack, scopes.last())?;
                    if let Kind::Element(element) = &mut doc.nodes[idx].kind {
                        element.self_closed = true;
                    }
                }
                Ok(Event::End(_)) => {
                    stack.pop();
                    scopes.pop();
                }
                Ok(Event::Text(text)) => {
                    // Entity references arrive as their own events, so this text is
                    // already free of `&...;` and escaping happens on write.
                    doc.push_node(&stack, Kind::Text(text.as_ref().to_owned()));
                }
                Ok(Event::GeneralRef(reference)) => {
                    // `&amp;`, `&#65;`, … — resolve what XML defines and keep anything
                    // else verbatim so a custom entity is not silently dropped.
                    let name = reference.as_ref();
                    match reference.resolve_char_ref() {
                        Ok(Some(character)) => {
                            doc.push_node(&stack, Kind::Text(character.to_string()))
                        }
                        _ => match quick_xml::escape::resolve_xml_entity(name) {
                            Some(value) => doc.push_node(&stack, Kind::Text(value.to_owned())),
                            None => doc.push_node(&stack, Kind::Raw(format!("&{};", name))),
                        },
                    }
                }
                Ok(Event::CData(data)) => {
                    let raw = data.as_ref();
                    doc.push_node(&stack, Kind::Raw(format!("<![CDATA[{}]]>", raw)));
                }
                Ok(Event::Comment(comment)) => {
                    let raw = comment.as_ref();
                    doc.push_node(&stack, Kind::Raw(format!("<!--{}-->", raw)));
                }
                Ok(Event::PI(pi)) => {
                    let raw = pi.as_ref();
                    doc.push_node(&stack, Kind::Raw(format!("<?{}?>", raw)));
                }
                Ok(Event::DocType(dt)) => {
                    let raw = dt.as_ref();
                    doc.push_node(&stack, Kind::Raw(format!("<!DOCTYPE {}>", raw)));
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(anyhow!("XML 解析失败: {}", e)),
            }
        }

        if doc.root.is_none() {
            return Err(anyhow!("XML 里没有根元素"));
        }

        Ok(doc)
    }

    fn open_element(
        &mut self,
        start: &BytesStart<'_>,
        stack: &[usize],
        scope: Option<&HashMap<String, String>>,
    ) -> Result<(usize, HashMap<String, String>)> {
        let mut scope = scope.cloned().unwrap_or_default();

        let name = start.name();
        let prefix = name.prefix().map(|p| p.as_ref().to_owned());
        let local = name.local_name().as_ref().to_owned();

        let mut attrs = Vec::new();
        for attr in start.attributes() {
            let attr = attr.map_err(|e| anyhow!("属性解析失败: {}", e))?;
            let key = attr.key;
            let key_prefix = key.prefix().map(|p| p.as_ref().to_owned());
            let key_local = key.local_name().as_ref().to_owned();
            #[allow(deprecated)]
            let value = attr
                .unescape_value()
                .map(|cow| cow.into_owned())
                .unwrap_or_else(|_| attr.value.as_ref().to_owned());

            // namespace declarations shape the scope, not the attribute list semantics
            match key_prefix.as_deref() {
                None if key_local == "xmlns" => scope.insert(String::new(), value.clone()),
                Some("xmlns") => scope.insert(key_local.clone(), value.clone()),
                _ => None,
            };

            attrs.push(Attr {
                prefix: key_prefix,
                local: key_local,
                ns: None,
                value,
            });
        }

        // resolve attribute namespaces now that this element's declarations are in scope
        for attr in &mut attrs {
            attr.ns = match attr.prefix.as_deref() {
                None | Some("xmlns") => None,
                Some(prefix) => scope.get(prefix).cloned(),
            };
        }

        let ns = match prefix.as_deref() {
            None => scope.get("").cloned(),
            Some(_) => prefix.as_ref().and_then(|p| scope.get(p).cloned()),
        };

        let idx = self.nodes.len();
        let parent = stack.last().copied();
        self.nodes.push(NodeData {
            parent,
            kind: Kind::Element(ElementData {
                prefix,
                local,
                ns,
                attrs,
                children: Vec::new(),
                self_closed: false,
            }),
        });

        if let Some(parent) = parent {
            if let Kind::Element(element) = &mut self.nodes[parent].kind {
                element.children.push(idx);
            }
        } else if self.root.is_none() {
            self.root = Some(idx);
        }

        Ok((idx, scope))
    }

    fn push_node(&mut self, stack: &[usize], kind: Kind) {
        let parent = match stack.last().copied() {
            Some(parent) => parent,
            None => return, // text outside the root element carries no meaning for us
        };

        let idx = self.nodes.len();
        self.nodes.push(NodeData {
            parent: Some(parent),
            kind,
        });

        if let Kind::Element(element) = &mut self.nodes[parent].kind {
            element.children.push(idx);
        }
    }

    pub fn element(&self, idx: usize) -> &ElementData {
        match &self.nodes[idx].kind {
            Kind::Element(element) => element,
            _ => panic!("node {} is not an element", idx),
        }
    }

    pub fn element_mut(&mut self, idx: usize) -> &mut ElementData {
        match &mut self.nodes[idx].kind {
            Kind::Element(element) => element,
            _ => panic!("node {} is not an element", idx),
        }
    }

    pub fn parent_of(&self, idx: usize) -> Option<usize> {
        self.nodes[idx].parent
    }

    /// Pre-order list of element descendants, root included.
    pub fn element_descendants(&self, root: usize) -> Vec<usize> {
        let mut out = Vec::new();
        let mut stack = vec![root];
        while let Some(idx) = stack.pop() {
            if let Kind::Element(element) = &self.nodes[idx].kind {
                out.push(idx);
                for child in element.children.iter().rev() {
                    stack.push(*child);
                }
            }
        }
        out
    }

    pub fn descendants(&self, local: &str, ns: &str) -> Vec<usize> {
        let root = match self.root {
            Some(root) => root,
            None => return Vec::new(),
        };

        self.element_descendants(root)
            .into_iter()
            .filter(|idx| {
                let element = self.element(*idx);
                element.local == local && element.ns.as_deref() == Some(ns)
            })
            .collect()
    }

    pub fn first_descendant(&self, parent: usize, local: &str, ns: &str) -> Option<usize> {
        self.element_descendants(parent).into_iter().skip(1).find(|idx| {
            let element = self.element(*idx);
            element.local == local && element.ns.as_deref() == Some(ns)
        })
    }

    pub fn first_child(&self, parent: usize, local: &str, ns: &str) -> Option<usize> {
        self.element(parent).children.iter().copied().find(|idx| {
            let element = self.element(*idx);
            element.local == local && element.ns.as_deref() == Some(ns)
        })
    }

    pub fn nearest_ancestor(&self, idx: usize, local: &str) -> Option<usize> {
        let mut current = self.parent_of(idx);
        while let Some(node) = current {
            if let Kind::Element(element) = &self.nodes[node].kind {
                if element.local == local {
                    return Some(node);
                }
            }
            current = self.parent_of(node);
        }
        None
    }

    pub fn attr(&self, idx: usize, ns: Option<&str>, local: &str) -> Option<&str> {
        self.element(idx)
            .attrs
            .iter()
            .find(|attr| attr.local == local && attr.ns.as_deref() == ns)
            .map(|attr| attr.value.as_str())
    }

    pub fn attr_owned(&self, idx: usize, ns: Option<&str>, local: &str) -> Option<String> {
        self.attr(idx, ns, local).map(|value| value.to_owned())
    }

    pub fn set_attr(&mut self, idx: usize, prefix: Option<&str>, local: &str, value: &str) {
        let element = self.element_mut(idx);
        if let Some(attr) = element
            .attrs
            .iter_mut()
            .find(|attr| attr.prefix.as_deref() == prefix && attr.local == local)
        {
            attr.value = value.to_owned();
            return;
        }

        element.attrs.push(Attr {
            prefix: prefix.map(|p| p.to_owned()),
            local: local.to_owned(),
            ns: None,
            value: value.to_owned(),
        });
    }

    pub fn remove_attr(&mut self, idx: usize, ns: Option<&str>, local: &str) {
        let element = self.element_mut(idx);
        element
            .attrs
            .retain(|attr| !(attr.local == local && attr.ns.as_deref() == ns));
    }

    pub fn text(&self, idx: usize) -> String {
        let mut out = String::new();
        for child in self.element(idx).children.iter() {
            if let Kind::Text(text) = &self.nodes[*child].kind {
                out.push_str(text);
            }
        }
        out
    }

    pub fn set_text(&mut self, idx: usize, value: &str) {
        self.element_mut(idx).self_closed = false;
        let children: Vec<usize> = self.element(idx).children.clone();
        for child in children {
            if let Kind::Text(_) = &self.nodes[child].kind {
                self.nodes[child].kind = Kind::Text(value.to_owned());
                // keep a single text node, the parsers accept either form
                return;
            }
        }

        let child = self.nodes.len();
        self.nodes.push(NodeData {
            parent: Some(idx),
            kind: Kind::Text(value.to_owned()),
        });
        self.element_mut(idx).children.insert(0, child);
    }

    pub fn append_element(
        &mut self,
        parent: usize,
        prefix: Option<&str>,
        local: &str,
        ns: Option<&str>,
    ) -> usize {
        let idx = self.nodes.len();
        self.nodes.push(NodeData {
            parent: Some(parent),
            kind: Kind::Element(ElementData {
                prefix: prefix.map(|p| p.to_owned()),
                local: local.to_owned(),
                ns: ns.map(|n| n.to_owned()),
                attrs: Vec::new(),
                children: Vec::new(),
                self_closed: false,
            }),
        });
        self.element_mut(parent).children.push(idx);
        idx
    }

    pub fn insert_child_after(&mut self, parent: usize, after: usize, child: usize) {
        let element = self.element_mut(parent);
        if let Some(position) = element.children.iter().position(|idx| *idx == after) {
            element.children.insert(position + 1, child);
        } else {
            element.children.push(child);
        }
        self.nodes[child].parent = Some(parent);
    }

    pub fn create_element(
        &mut self,
        prefix: Option<&str>,
        local: &str,
        ns: Option<&str>,
    ) -> usize {
        let idx = self.nodes.len();
        self.nodes.push(NodeData {
            parent: None,
            kind: Kind::Element(ElementData {
                prefix: prefix.map(|p| p.to_owned()),
                local: local.to_owned(),
                ns: ns.map(|n| n.to_owned()),
                attrs: Vec::new(),
                children: Vec::new(),
                self_closed: false,
            }),
        });
        idx
    }

    pub fn to_string(&self) -> String {
        let mut out = String::new();
        match self.decl.as_deref() {
            Some(decl) => out.push_str(&with_standalone(decl)),
            None => out.push_str("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"),
        }

        if let Some(root) = self.root {
            self.write_node(root, &mut out);
        }

        out
    }

    fn write_node(&self, idx: usize, out: &mut String) {
        match &self.nodes[idx].kind {
            Kind::Text(text) => out.push_str(&escape_text(text)),
            Kind::Raw(raw) => out.push_str(raw),
            Kind::Element(element) => {
                let name = match &element.prefix {
                    Some(prefix) => format!("{}:{}", prefix, element.local),
                    None => element.local.clone(),
                };

                out.push('<');
                out.push_str(&name);

                for attr in &element.attrs {
                    out.push(' ');
                    out.push_str(&attr.qualified());
                    out.push_str("=\"");
                    out.push_str(&escape_attr(&attr.value));
                    out.push('"');
                }

                if element.children.is_empty() {
                    out.push_str("/>");
                    return;
                }

                // An element that only carries an empty text node was self-closed in
                // the source; keep that spelling instead of inventing <x></x>.
                if element.self_closed {
                    out.push_str("/>");
                    return;
                }

                out.push('>');
                for child in &element.children {
                    self.write_node(*child, out);
                }
                out.push_str("</");
                out.push_str(&name);
                out.push('>');
            }
        }
    }
}

/// Normalises the XML declaration so the saved part says `standalone="yes"`,
/// which is what Word writes and what the old C# implementation produced.
fn with_standalone(decl: &str) -> String {
    let mut attrs: Vec<(String, String)> = Vec::new();
    let mut rest = decl
        .trim_start_matches("<?")
        .trim_end_matches("?>")
        .trim();

    while let Some(equals) = rest.find('=') {
        let key = rest[..equals]
            .split_whitespace()
            .last()
            .unwrap_or("")
            .to_owned();
        let after = rest[equals + 1..].trim_start();
        let quote = match after.chars().next() {
            Some(quote @ ('"' | '\'')) => quote,
            _ => break,
        };

        let inner = &after[1..];
        let Some(end) = inner.find(quote) else {
            break;
        };

        if !key.is_empty() && key != "xml" && key != "standalone" {
            attrs.push((key, inner[..end].to_owned()));
        }

        rest = inner[end + 1..].trim_start();
    }

    attrs.push(("standalone".to_string(), "yes".to_string()));

    let rendered: Vec<String> = attrs
        .into_iter()
        .map(|(key, value)| format!("{}=\"{}\"", key, value))
        .collect();

    format!("<?xml {}?>", rendered.join(" "))
}

/// Element content only needs `&`, `<` and `>` escaped; quotes stay literal so a
/// formula like `A1&"kg"` keeps its original spelling.
pub fn escape_text(value: &str) -> String {
    let mut out = String::with_capacity(value.len());
    for character in value.chars() {
        match character {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            other => out.push(other),
        }
    }
    out
}

pub fn escape_attr(value: &str) -> String {
    let mut out = String::with_capacity(value.len());
    for character in value.chars() {
        match character {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            other => out.push(other),
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn round_trips_namespaced_document() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body><a:xfrm rot="5400000"/></w:body></w:document>"#;

        let doc = Document::parse(xml).unwrap();
        let found = doc.descendants("xfrm", NS_A);
        assert_eq!(found.len(), 1);
        assert_eq!(doc.attr(found[0], None, "rot"), Some("5400000"));

        let rendered = doc.to_string();
        assert!(rendered.starts_with("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"));
        assert!(rendered.contains("<a:xfrm rot=\"5400000\"/>"));
    }

    #[test]
    fn keeps_ampersand_text() {
        let doc = Document::parse(r#"<r>A1&amp;"kg"</r>"#).unwrap();
        let root = doc.root.unwrap();
        assert_eq!(doc.text(root), r#"A1&"kg""#);
        assert_eq!(doc.to_string(), r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><r>A1&amp;"kg"</r>"#);
    }

    #[test]
    fn resolves_attribute_prefix_to_namespace() {
        let xml = r#"<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:embed="rId4"/></pic:pic>"#;

        let doc = Document::parse(xml).unwrap();
        let blip = doc.descendants("blip", NS_A);
        assert_eq!(blip.len(), 1);
        assert_eq!(doc.attr(blip[0], Some(NS_R), "embed"), Some("rId4"));
    }
}
