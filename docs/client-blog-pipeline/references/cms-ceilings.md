# CMS publishing ceilings

What can and cannot be automated depends almost entirely on the client's platform.
Establish this before promising anything, because the answer sets the last step of
the pipeline and cannot be worked around by better code.

Platforms change. Verify the current state with a search rather than trusting this
file, which reflects the position in 2026.

---

## The question to answer

**Does the platform expose a public API that can create and update a blog post?**

Not a forms API, not a commerce API, not a webhook that fires on an order. An
endpoint that accepts a new post with a title, body, slug and meta description.

If yes, the pipeline can run end to end. If no, someone pastes.

---

## Squarespace

No public API for pages or blog posts. The available APIs cover orders, products,
inventory, transactions, discounts, contacts, analytics and domains — all commerce
and infrastructure. There is no Pages, Blog, Content, SEO or Media API, and webhook
events are limited to orders, contacts and addresses.

This is an architectural decision rather than a gap waiting to be filled, so do not
plan around it changing.

**What still works**

- `?format=json` on any URL returns the page structure. Officially not a substitute
  for an API and subject to change, but usable for auditing.
- `/sitemap.xml` and `/blog?format=rss` for crawling what exists.
- Code injection for JSON-LD, which covers structured data properly.

**What does not**

- Zapier has no action for creating a post; its connector is trigger-only.
- n8n has no dedicated node beyond HTTP calls to the commerce API.
- Developer Mode edits templates, not content.
- Bulk WordPress XML import exists but lands content in a new unlinked blog page,
  drops image captions and galleries, and is unsuitable for routine publishing.

**Browser automation** can drive the editor, and it is the only route to true
end-to-end automation. Weigh it carefully: the acceptable use policy restricts
access by means other than the supported public interfaces, the editor DOM carries
no stability guarantee, and two-factor authentication complicates unattended login.
Running it on a client's account puts the risk on the operator. For four minutes a
week of pasting, it is rarely worth it.

**Conclusion**: the client publishes. Build the publish package well.

---

## WordPress

No ceiling. The core REST API at `/wp-json/wp/v2/` gives full CRUD on posts, pages,
media, taxonomies and custom post types, authenticated with application passwords
built into core. WP-CLI handles bulk operations without HTTP timeouts, and custom
code can extend anything.

SEO plugin fields are exposed as post meta — Yoast uses `_yoast_wpseo_title` and
`_yoast_wpseo_metadesc`, Rank Math uses `rank_math_title` and
`rank_math_description`.

**The trap worth knowing**: WordPress silently discards unregistered meta sent
through REST. The response returns 200 and the value is not saved. Register each
key with `register_post_meta()` and `show_in_rest => true` first, and read back
with `?context=edit` as an authenticated user.

With WordPress the pipeline can create the post as a draft and leave a one-click
approval, instead of a copy-paste step.

**The cost is security.** Most WordPress vulnerabilities are in plugins rather than
core, and exploitation windows are short. Minimums: a dedicated low-privilege user
rather than an administrator, a separate application password per service, HTTPS
only, automatic core updates, and a backup before any bulk operation.

---

## Other hosted builders

Wix, Webflow, Ghost and Shopify differ, and their APIs move. Check current
documentation for a content-creation endpoint before scoping. Webflow and Ghost
historically expose content APIs; Wix is more limited.

---

## Designing around the ceiling

**With an API**: generate, review, create as draft, notify for one-click approval,
publish. Fully automated up to a single confirmation.

**Without one**: generate, review, produce a publish package, hand it to whoever
maintains the site. Automated up to the paste.

The publish package is what makes the manual step tolerable. It should contain the
formatted article body, the SEO title, meta description and slug ready to copy, the
schema type, the author byline, and each internal link as an anchor phrase paired
with its destination. Written well it turns a twenty-minute job into five minutes,
and the person doing it needs no judgement.

Send the package to whoever actually publishes. If that is the client, address the
email to them in plain language with numbered steps, and set the reply-to so
questions come back to the operator.

---

## Framing the ceiling in a proposal

State it in the first conversation. A limitation disclosed up front is a sign of
competence; the same limitation discovered in week three looks like a failure.

It also opens a second engagement. "Your platform caps what we can automate. We can
work within it now, and migrating is a separate project that removes the cap and
lets us optimise the existing posts too." That is honest, and it is two contracts
rather than one.
