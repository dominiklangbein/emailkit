import { describe, expect, it } from "vitest";

import {
  buildMimeMessage,
  formatMimeAddressList,
  parseAddressListHeader,
} from "../src/utils/mime";

const baseInput = {
  from: { email: "sender@example.com", name: "Sender" },
  to: { email: "recipient@example.com", name: "Recipient" },
  subject: "Hello",
  text: "Body",
  messageId: "<message@example.com>",
};

describe("mime utilities", () => {
  it("collapses CRLF in rendered header values", () => {
    const message = buildMimeMessage({
      ...baseInput,
      from: {
        email: "sender@example.com\r\nBcc: attacker@example.com",
        name: "Sender\r\nX-Evil: yes",
      },
      to: {
        email: "recipient@example.com\r\nCc: attacker@example.com",
        name: "Recipient",
      },
      subject: "Hello\r\nBcc: attacker@example.com",
      messageId: "<message@example.com>\r\nBcc: attacker@example.com",
      replyTo: [
        {
          email: "reply@example.com\r\nBcc: attacker@example.com",
          name: "Replies",
        },
      ],
      inReplyTo: "<previous@example.com>\r\nBcc: attacker@example.com",
      references: ["<root@example.com>\r\nBcc: attacker@example.com"],
      headers: {
        "X-Custom": "ok\r\nBcc: attacker@example.com",
      },
      attachments: [
        {
          filename: "invoice.pdf\r\nBcc: attacker@example.com",
          contentType: "application/pdf\r\nBcc: attacker@example.com",
          content: "pdf",
          contentId: "invoice\r\nBcc: attacker@example.com",
          isInline: true,
        },
      ],
    });

    expect(message).not.toContain("\r\nBcc: attacker@example.com");
    expect(message).not.toContain("\r\nCc: attacker@example.com");
    expect(message).not.toContain("\r\nX-Evil: yes");
    expect(message).toContain("Bcc: attacker@example.com");
    expect(message).toContain("Cc: attacker@example.com");
  });

  it("rejects invalid custom header names", () => {
    expect(() =>
      buildMimeMessage({
        ...baseInput,
        headers: {
          "X-Good\r\nBcc": "attacker@example.com",
        },
      }),
    ).toThrow(TypeError);
  });

  it("parses bare, angle-bracketed, quoted, escaped and encoded address lists", () => {
    expect(
      parseAddressListHeader(
        [
          "plain@example.com",
          "<bare-angle@example.com>",
          '"Alice S" <alice@example.com>',
          '"Doe, Jane" <jane@example.com>',
          '"O\\"Connor, Pat" <pat@example.com>',
          '"A\\\\B, C" <slash@example.com>',
          "=?UTF-8?B?TcO8bGxlciwgTWF4?= <max@example.com>",
          "<>",
          "",
        ].join(", "),
      ),
    ).toEqual([
      { email: "plain@example.com" },
      { email: "bare-angle@example.com" },
      { name: "Alice S", email: "alice@example.com" },
      { name: "Doe, Jane", email: "jane@example.com" },
      { name: 'O"Connor, Pat', email: "pat@example.com" },
      { name: "A\\B, C", email: "slash@example.com" },
      { name: "Müller, Max", email: "max@example.com" },
    ]);
  });

  it("round-trips formatted address lists with quotes, commas and non-ASCII names", () => {
    const addresses = [
      { email: "plain@example.com" },
      { name: "Doe, Jane", email: "jane@example.com" },
      { name: 'O"Connor, Pat', email: "pat@example.com" },
      { name: "Müller, Max", email: "max@example.com" },
    ];

    expect(parseAddressListHeader(formatMimeAddressList(addresses))).toEqual(
      addresses,
    );
  });
});
