#pragma once

#include <algorithm>
#include <cctype>
#include <cmath>
#include <functional>
#include <memory>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include <pugixml.hpp>

namespace huxerui::office::internal {

enum class MathNodeKind {
  Row,
  Text,
  Operator,
  Fraction,
  Radical,
  Script,
  Group,
};

struct MathNode {
  MathNodeKind kind = MathNodeKind::Row;
  std::string text;
  bool italic = false;
  bool is_big_op = false;
  bool show_parens = true;
  std::vector<MathNode> children;
  std::unique_ptr<MathNode> num;
  std::unique_ptr<MathNode> den;
  std::unique_ptr<MathNode> body;
  std::unique_ptr<MathNode> sup;
  std::unique_ptr<MathNode> sub;
};

namespace math_detail {

enum class TokKind {
  Ident,
  Number,
  Op,
  Slash,
  Caret,
  Underscore,
  LParen,
  RParen,
  LBrace,
  RBrace,
  Symbol,
  End,
};

struct Token {
  TokKind kind = TokKind::End;
  std::string text;
};

inline bool IsAsciiAlpha(char c) {
  return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z');
}

inline bool IsAsciiDigit(char c) {
  return c >= '0' && c <= '9';
}

inline std::vector<Token> TokenizeMath(std::string_view s) {
  std::vector<Token> toks;
  std::size_t i = 0;
  while (i < s.size()) {
    const unsigned char ch = static_cast<unsigned char>(s[i]);
    if (ch <= ' ') {
      ++i;
      continue;
    }
    if (s.substr(i, 3) == "+/-") {
      toks.push_back({TokKind::Op, "\xC2\xB1"}); // ±
      i += 3;
      continue;
    }
    if (s.substr(i, 2) == "!=") {
      toks.push_back({TokKind::Op, "\xE2\x89\xA0"}); // ≠
      i += 2;
      continue;
    }
    if (s.substr(i, 2) == "<=") {
      toks.push_back({TokKind::Op, "\xE2\x89\xA4"}); // ≤
      i += 2;
      continue;
    }
    if (s.substr(i, 2) == ">=") {
      toks.push_back({TokKind::Op, "\xE2\x89\xA5"}); // ≥
      i += 2;
      continue;
    }
    if (s.substr(i, 2) == "->") {
      toks.push_back({TokKind::Op, "\xE2\x86\x92"}); // →
      i += 2;
      continue;
    }
    if (s.substr(i, 2) == "..") {
      toks.push_back({TokKind::Op, "\xE2\x80\xA6"}); // …
      i += 2;
      continue;
    }
    // Optional leading backslash for LaTeX-like tokens (\frac, \sqrt, \pi, \sum, \int)
    if (s[i] == '\\' && i + 1 < s.size() && IsAsciiAlpha(s[i + 1])) {
      ++i;
      const std::size_t st = i;
      while (i < s.size() && IsAsciiAlpha(s[i])) ++i;
      toks.push_back({TokKind::Ident, std::string(s.substr(st, i - st))});
      continue;
    }
    if (IsAsciiAlpha(s[i])) {
      const std::size_t st = i;
      while (i < s.size() && IsAsciiAlpha(s[i])) ++i;
      toks.push_back({TokKind::Ident, std::string(s.substr(st, i - st))});
      continue;
    }
    if (IsAsciiDigit(s[i])) {
      const std::size_t st = i;
      while (i < s.size() && (IsAsciiDigit(s[i]) || (s[i] == '.' && i + 1 < s.size() && IsAsciiDigit(s[i + 1])))) {
        ++i;
      }
      toks.push_back({TokKind::Number, std::string(s.substr(st, i - st))});
      continue;
    }
    if (s[i] == '/') {
      toks.push_back({TokKind::Slash, "/"});
      ++i;
      continue;
    }
    if (s[i] == '^') {
      toks.push_back({TokKind::Caret, "^"});
      ++i;
      continue;
    }
    if (s[i] == '_') {
      toks.push_back({TokKind::Underscore, "_"});
      ++i;
      continue;
    }
    if (s[i] == '(') {
      toks.push_back({TokKind::LParen, "("});
      ++i;
      continue;
    }
    if (s[i] == ')') {
      toks.push_back({TokKind::RParen, ")"});
      ++i;
      continue;
    }
    if (s[i] == '{') {
      toks.push_back({TokKind::LBrace, "{"});
      ++i;
      continue;
    }
    if (s[i] == '}') {
      toks.push_back({TokKind::RBrace, "}"});
      ++i;
      continue;
    }
    if (s[i] == '*') {
      toks.push_back({TokKind::Op, "\xC2\xB7"}); // ·
      ++i;
      continue;
    }
    if (s[i] == '+' || s[i] == '-' || s[i] == '=' || s[i] == '<' || s[i] == '>' || s[i] == ',' || s[i] == ';') {
      toks.push_back({TokKind::Op, std::string(1, s[i])});
      ++i;
      continue;
    }
    // Consume full UTF-8 codepoint
    std::size_t len = 1;
    if ((ch & 0xE0u) == 0xC0u) len = 2;
    else if ((ch & 0xF0u) == 0xE0u) len = 3;
    else if ((ch & 0xF8u) == 0xF0u) len = 4;
    if (i + len > s.size()) len = s.size() - i;
    const std::string sym(s.substr(i, len));
    if (sym == "\xC2\xB1" || sym == "\xE2\x89\xA0" || sym == "\xE2\x89\xA4" || sym == "\xE2\x89\xA5" ||
        sym == "\xE2\x86\x92" || sym == "\xC3\x97" || sym == "\xC3\xB7" || sym == "\xE2\x88\x92") {
      toks.push_back({TokKind::Op, sym});
    } else {
      toks.push_back({TokKind::Symbol, sym});
    }
    i += len;
  }
  toks.push_back({TokKind::End, ""});
  return toks;
}

inline MathNode MakeTextNode(std::string text, bool italic, bool big_op = false) {
  MathNode n;
  n.kind = MathNodeKind::Text;
  n.text = std::move(text);
  n.italic = italic;
  n.is_big_op = big_op;
  return n;
}

inline MathNode MakeOpNode(std::string text) {
  MathNode n;
  n.kind = MathNodeKind::Operator;
  n.text = std::move(text);
  return n;
}

inline MathNode UnwrapGroup(MathNode node) {
  if (node.kind == MathNodeKind::Group) {
    if (node.children.size() == 1) return std::move(node.children.front());
    MathNode row;
    row.kind = MathNodeKind::Row;
    row.children = std::move(node.children);
    return row;
  }
  return node;
}

inline bool IsKnownFunction(std::string_view id) {
  return id == "sin" || id == "cos" || id == "tan" || id == "cot" || id == "sec" || id == "csc" ||
         id == "log" || id == "ln" || id == "lim" || id == "exp" || id == "max" || id == "min" ||
         id == "det" || id == "mod" || id == "gcd";
}

inline bool MapSpecialIdent(std::string_view id, std::string& out, bool& italic, bool& big_op) {
  italic = true;
  big_op = false;
  if (id == "pi") { out = "\xCF\x80"; return true; }
  if (id == "alpha") { out = "\xCE\xB1"; return true; }
  if (id == "beta") { out = "\xCE\xB2"; return true; }
  if (id == "gamma") { out = "\xCE\xB3"; return true; }
  if (id == "delta") { out = "\xCE\xB4"; return true; }
  if (id == "Delta") { out = "\xCE\x94"; italic = false; return true; }
  if (id == "epsilon") { out = "\xCE\xB5"; return true; }
  if (id == "theta") { out = "\xCE\xB8"; return true; }
  if (id == "lambda") { out = "\xCE\xBB"; return true; }
  if (id == "mu") { out = "\xCE\xBC"; return true; }
  if (id == "sigma") { out = "\xCF\x83"; return true; }
  if (id == "Sigma") { out = "\xCE\xA3"; italic = false; return true; }
  if (id == "phi") { out = "\xCF\x86"; return true; }
  if (id == "omega") { out = "\xCF\x89"; return true; }
  if (id == "Omega") { out = "\xCE\xA9"; italic = false; return true; }
  if (id == "infty" || id == "inf") { out = "\xE2\x88\x9E"; italic = false; return true; }
  if (id == "partial") { out = "\xE2\x88\x82"; italic = false; return true; }
  if (id == "sum") { out = "\xE2\x88\x91"; italic = false; big_op = true; return true; }
  if (id == "int") { out = "\xE2\x88\xAB"; italic = false; big_op = true; return true; }
  if (id == "prod") { out = "\xE2\x88\x8F"; italic = false; big_op = true; return true; }
  if (id == "pm") { out = "\xC2\xB1"; italic = false; return true; }
  if (id == "times") { out = "\xC3\x97"; italic = false; return true; }
  if (id == "cdot") { out = "\xC2\xB7"; italic = false; return true; }
  if (id == "dx" || id == "dy" || id == "dt") { out = std::string(id); italic = true; return true; }
  return false;
}

class MathParser {
public:
  explicit MathParser(std::vector<Token> toks) : toks_(std::move(toks)) {}

  MathNode ParseExpr(int depth = 0) {
    if (depth > 32) return MakeTextNode("", false);
    MathNode row;
    row.kind = MathNodeKind::Row;
    while (!AtStop()) {
      row.children.push_back(ParseFraction(depth + 1));
      if (Peek().kind == TokKind::Op) {
        row.children.push_back(MakeOpNode(Consume().text));
      } else {
        break;
      }
    }
    if (row.children.size() == 1) return std::move(row.children.front());
    return row;
  }

private:
  const Token& Peek() const { return toks_[std::min(pos_, toks_.size() - 1)]; }
  Token Consume() {
    Token t = Peek();
    if (pos_ + 1 < toks_.size()) ++pos_;
    return t;
  }
  bool AtStop() const {
    const TokKind k = Peek().kind;
    return k == TokKind::End || k == TokKind::RParen || k == TokKind::RBrace;
  }

  MathNode ParseFraction(int depth) {
    MathNode left = ParseProduct(depth + 1);
    while (Peek().kind == TokKind::Slash) {
      Consume();
      MathNode right = ParseProduct(depth + 1);
      MathNode frac;
      frac.kind = MathNodeKind::Fraction;
      frac.num = std::make_unique<MathNode>(UnwrapGroup(std::move(left)));
      frac.den = std::make_unique<MathNode>(UnwrapGroup(std::move(right)));
      left = std::move(frac);
    }
    return left;
  }

  MathNode ParseProduct(int depth) {
    MathNode row;
    row.kind = MathNodeKind::Row;
    // Allow leading unary +/- (e.g., -b or +/-sqrt(...))
    if (Peek().kind == TokKind::Op &&
        (Peek().text == "-" || Peek().text == "+" || Peek().text == "\xC2\xB1" || Peek().text == "\xE2\x88\x92")) {
      row.children.push_back(MakeTextNode(Consume().text, false));
    }
    while (!AtStop()) {
      const TokKind k = Peek().kind;
      if (k == TokKind::Op || k == TokKind::Slash) break;
      const std::size_t before = pos_;
      row.children.push_back(ParseScript(depth + 1));
      if (pos_ == before) {
        if (pos_ + 1 < toks_.size()) ++pos_;
        else break;
      }
    }
    if (row.children.size() == 1) return std::move(row.children.front());
    return row;
  }

  MathNode ParseScript(int depth) {
    MathNode base = ParseAtom(depth + 1);
    std::unique_ptr<MathNode> sup;
    std::unique_ptr<MathNode> sub;
    while (Peek().kind == TokKind::Caret || Peek().kind == TokKind::Underscore) {
      const TokKind k = Consume().kind;
      MathNode arg = UnwrapGroup(ParseAtom(depth + 1));
      if (k == TokKind::Caret) sup = std::make_unique<MathNode>(std::move(arg));
      else sub = std::make_unique<MathNode>(std::move(arg));
    }
    if (!sup && !sub) return base;
    MathNode scr;
    scr.kind = MathNodeKind::Script;
    scr.body = std::make_unique<MathNode>(std::move(base));
    scr.sup = std::move(sup);
    scr.sub = std::move(sub);
    return scr;
  }

  MathNode ParseAtom(int depth) {
    if (depth > 32 || AtStop()) return MakeTextNode("", false);
    const Token t = Consume();
    if (t.kind == TokKind::LParen) {
      MathNode g;
      g.kind = MathNodeKind::Group;
      g.show_parens = true;
      if (Peek().kind != TokKind::RParen && Peek().kind != TokKind::End) {
        g.children.push_back(ParseExpr(depth + 1));
      }
      if (Peek().kind == TokKind::RParen) Consume();
      return g;
    }
    if (t.kind == TokKind::LBrace) {
      MathNode g;
      g.kind = MathNodeKind::Group;
      g.show_parens = false;
      if (Peek().kind != TokKind::RBrace && Peek().kind != TokKind::End) {
        g.children.push_back(ParseExpr(depth + 1));
      }
      if (Peek().kind == TokKind::RBrace) Consume();
      return g;
    }
    if (t.kind == TokKind::Ident) {
      if (t.text == "sqrt") {
        MathNode rad;
        rad.kind = MathNodeKind::Radical;
        rad.body = std::make_unique<MathNode>(UnwrapGroup(ParseAtom(depth + 1)));
        return rad;
      }
      if (t.text == "frac") {
        MathNode num = UnwrapGroup(ParseAtom(depth + 1));
        MathNode den = UnwrapGroup(ParseAtom(depth + 1));
        MathNode frac;
        frac.kind = MathNodeKind::Fraction;
        frac.num = std::make_unique<MathNode>(std::move(num));
        frac.den = std::make_unique<MathNode>(std::move(den));
        return frac;
      }
      std::string mapped;
      bool italic = true;
      bool big_op = false;
      if (MapSpecialIdent(t.text, mapped, italic, big_op)) {
        return MakeTextNode(std::move(mapped), italic, big_op);
      }
      if (IsKnownFunction(t.text)) {
        return MakeTextNode(t.text, false);
      }
      // Split multi-letter algebraic products like "mc" or "ac" when followed by script (e.g. mc^2 -> m, c^2)
      if (t.text.size() > 1 && (Peek().kind == TokKind::Caret || Peek().kind == TokKind::Underscore)) {
        // Put last char as the base of the upcoming script by rewinding? Keep simple: render identifier italic.
        // Better: split prefix and keep last char as base!
        const std::string prefix = t.text.substr(0, t.text.size() - 1);
        const std::string last = t.text.substr(t.text.size() - 1);
        // Handle script right here so "mc^2" attaches "^2" only to "c"!
        std::unique_ptr<MathNode> sup;
        std::unique_ptr<MathNode> sub;
        while (Peek().kind == TokKind::Caret || Peek().kind == TokKind::Underscore) {
          const TokKind sk = Consume().kind;
          MathNode arg = UnwrapGroup(ParseAtom(depth + 1));
          if (sk == TokKind::Caret) sup = std::make_unique<MathNode>(std::move(arg));
          else sub = std::make_unique<MathNode>(std::move(arg));
        }
        MathNode row;
        row.kind = MathNodeKind::Row;
        row.children.push_back(MakeTextNode(prefix, true));
        MathNode scr;
        scr.kind = MathNodeKind::Script;
        scr.body = std::make_unique<MathNode>(MakeTextNode(last, true));
        scr.sup = std::move(sup);
        scr.sub = std::move(sub);
        row.children.push_back(std::move(scr));
        return row;
      }
      return MakeTextNode(t.text, true);
    }
    if (t.kind == TokKind::Number) {
      return MakeTextNode(t.text, false);
    }
    if (t.kind == TokKind::Symbol) {
      if (t.text == "\xE2\x88\x9A") { // √
        MathNode rad;
        rad.kind = MathNodeKind::Radical;
        rad.body = std::make_unique<MathNode>(UnwrapGroup(ParseAtom(depth + 1)));
        return rad;
      }
      const bool big = (t.text == "\xE2\x88\x91" || t.text == "\xE2\x88\xAB" || t.text == "\xE2\x88\x8F");
      return MakeTextNode(t.text, !big, big);
    }
    return MakeTextNode(t.text, false);
  }

  std::vector<Token> toks_;
  std::size_t pos_ = 0;
};

} // namespace math_detail

inline MathNode ParseMathExpression(std::string_view expr) {
  math_detail::MathParser parser(math_detail::TokenizeMath(expr));
  return parser.ParseExpr();
}

inline void EmitOmmlNode(pugi::xml_node parent, const MathNode& node) {
  auto emit_run = [&](const std::string& txt) {
    if (txt.empty()) return;
    auto mr = parent.append_child("m:r");
    auto mt = mr.append_child("m:t");
    mt.append_attribute("xml:space") = "preserve";
    mt.text().set(txt.c_str());
  };
  switch (node.kind) {
    case MathNodeKind::Text:
      emit_run(node.text);
      return;
    case MathNodeKind::Operator:
      emit_run(node.text == "," || node.text == ";" ? (node.text + " ") : (" " + node.text + " "));
      return;
    case MathNodeKind::Row:
      for (const auto& ch : node.children) EmitOmmlNode(parent, ch);
      return;
    case MathNodeKind::Group:
      if (node.show_parens) emit_run("(");
      for (const auto& ch : node.children) EmitOmmlNode(parent, ch);
      if (node.show_parens) emit_run(")");
      return;
    case MathNodeKind::Fraction: {
      auto f = parent.append_child("m:f");
      auto num = f.append_child("m:num");
      auto den = f.append_child("m:den");
      if (node.num) EmitOmmlNode(num, *node.num);
      if (node.den) EmitOmmlNode(den, *node.den);
      return;
    }
    case MathNodeKind::Radical: {
      auto r = parent.append_child("m:rad");
      auto rpr = r.append_child("m:radPr");
      rpr.append_child("m:degHide").append_attribute("m:val") = "1";
      r.append_child("m:deg");
      auto e = r.append_child("m:e");
      if (node.body) EmitOmmlNode(e, *node.body);
      return;
    }
    case MathNodeKind::Script: {
      if (node.sup && node.sub) {
        auto ss = parent.append_child("m:sSubSup");
        if (node.body) EmitOmmlNode(ss.append_child("m:e"), *node.body);
        EmitOmmlNode(ss.append_child("m:sub"), *node.sub);
        EmitOmmlNode(ss.append_child("m:sup"), *node.sup);
      } else if (node.sup) {
        auto ss = parent.append_child("m:sSup");
        if (node.body) EmitOmmlNode(ss.append_child("m:e"), *node.body);
        EmitOmmlNode(ss.append_child("m:sup"), *node.sup);
      } else if (node.sub) {
        auto ss = parent.append_child("m:sSub");
        if (node.body) EmitOmmlNode(ss.append_child("m:e"), *node.body);
        EmitOmmlNode(ss.append_child("m:sub"), *node.sub);
      } else if (node.body) {
        EmitOmmlNode(parent, *node.body);
      }
      return;
    }
  }
}

} // namespace huxerui::office::internal
