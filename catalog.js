/**
 * MathJod - symbol/template catalog and pure helpers used by the editor.
 *
 * Catalog entry: [latex, name, extra search keywords, what the user can type instead]
 * In `latex`, #@ = the selection or the term before the cursor, #0 = the selection
 * (or an empty box), #? = an empty box.
 */
(function (root) {
  const STRUCTURES = [
    ['\\frac{#@}{#?}', 'Fraction', 'divide over ratio', '/'],
    ['#@^{#?}', 'Power / superscript', 'exponent index raised', '^'],
    ['#@_{#?}', 'Subscript', 'index lower', '_'],
    ['#@_{#?}^{#?}', 'Subscript and superscript', 'index power'],
    ['#@^{2}', 'Squared', 'power two square'],
    ['\\sqrt{#0}', 'Square root', 'radical surd', 'sqrt'],
    ['\\sqrt[3]{#0}', 'Cube root', 'radical third', 'cbrt'],
    ['\\sqrt[#?]{#0}', 'Nth root', 'radical', 'nthroot'],
    ['\\left(#0\\right)', 'Parentheses', 'brackets round', '('],
    ['\\left[#0\\right]', 'Square brackets', '', '['],
    ['\\left\\{#0\\right\\}', 'Braces', 'curly brackets set'],
    ['\\left|#0\\right|', 'Absolute value', 'modulus bars', '|'],
    ['\\left\\Vert #0\\right\\Vert', 'Norm', 'length magnitude vector'],
    ['\\left\\lfloor #0\\right\\rfloor', 'Floor', 'round down', 'floor'],
    ['\\left\\lceil #0\\right\\rceil', 'Ceiling', 'round up', 'ceil'],
    ['\\int_{#?}^{#?}#0\\,dx', 'Definite integral', 'integrate calculus area', 'int'],
    ['\\int #0\\,dx', 'Indefinite integral', 'integrate antiderivative calculus'],
    ['\\iint #0\\,dA', 'Double integral', 'integrate calculus'],
    ['\\oint #0\\,ds', 'Contour integral', 'integrate closed line calculus'],
    ['\\sum_{#?}^{#?}#0', 'Summation', 'sum sigma total series', 'sum'],
    ['\\prod_{#?}^{#?}#0', 'Product', 'multiply pi series', 'prod'],
    ['\\lim_{#?\\to #?}#0', 'Limit', 'approaches calculus', 'lim'],
    ['\\frac{d}{dx}#0', 'Derivative', 'differentiate calculus dy dx'],
    ['\\frac{\\partial #?}{\\partial #?}', 'Partial derivative', 'differentiate calculus'],
    ['\\log_{#?}#0', 'Logarithm', 'log base', 'log'],
    ['\\binom{#?}{#?}', 'Binomial coefficient', 'choose combination nCr'],
    ['\\vec{#0}', 'Vector arrow', 'accent'],
    ['\\overline{#0}', 'Overline / bar', 'mean average conjugate segment'],
    ['\\hat{#0}', 'Hat', 'unit vector estimate accent'],
    ['\\dot{#0}', 'Dot', 'time derivative accent'],
    ['\\overbrace{#0}^{#?}', 'Overbrace', 'annotation'],
    ['\\underbrace{#0}_{#?}', 'Underbrace', 'annotation'],
    ['\\begin{cases}#? & #?\\\\#? & #?\\end{cases}', 'Piecewise / cases', 'system brace conditions function'],
    ['\\begin{aligned}#? &= #?\\\\#? &= #?\\end{aligned}', 'Aligned steps', 'multi line equations working system'],
    ['\\begin{pmatrix}#? & #?\\\\#? & #?\\end{pmatrix}', '2×2 matrix', 'array table grid'],
    ['\\begin{pmatrix}#? & #? & #?\\\\#? & #? & #?\\\\#? & #? & #?\\end{pmatrix}', '3×3 matrix', 'array table grid'],
    ['\\begin{vmatrix}#? & #?\\\\#? & #?\\end{vmatrix}', 'Determinant', 'matrix']
  ];

  const greek = (names) => names.split(' ').map((n) => ['\\' + n, n, 'greek letter']);
  const GREEK = greek(
    'alpha beta gamma delta epsilon varepsilon zeta eta theta vartheta iota kappa lambda mu nu xi pi rho ' +
    'sigma tau upsilon phi varphi chi psi omega Gamma Delta Theta Lambda Xi Pi Sigma Upsilon Phi Psi Omega'
  ).map((e) => (['Upsilon'].includes(e[1]) ? e : [...e, e[1]]));

  const SYMBOL_GROUPS = {
    'Operators': [
      ['\\pm', 'Plus or minus', '', '+-'],
      ['\\mp', 'Minus or plus'],
      ['\\times', 'Times', 'multiply cross', 'xx'],
      ['\\cdot', 'Multiplication dot', 'times', '*'],
      ['\\div', 'Divide', 'division', '-:'],
      ['\\circ', 'Composition / ring', 'function of', '@'],
      ['^{\\circ}', 'Degrees', 'angle temperature'],
      ['\\infty', 'Infinity', '', 'oo'],
      ['\\partial', 'Partial', 'derivative', 'del'],
      ['\\nabla', 'Nabla / gradient', 'del', 'grad'],
      ['\\ldots', 'Dots', 'ellipsis', '...'],
      ['\\cdots', 'Centred dots', 'ellipsis'],
      ['\\angle', 'Angle', 'geometry'],
      ['\\triangle', 'Triangle', 'geometry']
    ],
    'Relations': [
      ['\\neq', 'Not equal', '', '!='],
      ['\\leq', 'Less than or equal', '', '<='],
      ['\\geq', 'Greater than or equal', '', '>='],
      ['\\ll', 'Much less than', '', '<<'],
      ['\\gg', 'Much greater than', '', '>>'],
      ['\\approx', 'Approximately equal', 'almost', '~~'],
      ['\\equiv', 'Identical / equivalent', 'congruent modulo'],
      ['\\cong', 'Congruent', 'geometry'],
      ['\\sim', 'Similar', 'tilde distributed'],
      ['\\propto', 'Proportional to', '', 'prop'],
      ['\\parallel', 'Parallel', 'geometry'],
      ['\\perp', 'Perpendicular', 'geometry right angle']
    ],
    'Sets & logic': [
      ['\\in', 'Element of', 'member belongs set'],
      ['\\notin', 'Not an element of', 'set', '!in'],
      ['\\subset', 'Subset', '', 'sub'],
      ['\\subseteq', 'Subset or equal', '', 'sube'],
      ['\\cup', 'Union', 'set', 'uu'],
      ['\\cap', 'Intersection', 'set', 'nn'],
      ['\\setminus', 'Set difference', 'minus'],
      ['\\emptyset', 'Empty set', 'null'],
      ['\\mathbb{N}', 'Natural numbers', 'set', 'NN'],
      ['\\mathbb{Z}', 'Integers', 'set', 'ZZ'],
      ['\\mathbb{Q}', 'Rational numbers', 'set', 'QQ'],
      ['\\mathbb{R}', 'Real numbers', 'set', 'RR'],
      ['\\mathbb{C}', 'Complex numbers', 'set', 'CC'],
      ['\\forall', 'For all', 'every logic', 'AA'],
      ['\\exists', 'There exists', 'logic', 'EE'],
      ['\\land', 'And', 'logic conjunction', '&&'],
      ['\\lor', 'Or', 'logic disjunction', 'vv'],
      ['\\neg', 'Not', 'logic negation'],
      ['\\therefore', 'Therefore', 'logic', ':.'],
      ['\\because', 'Because', 'logic']
    ],
    'Arrows': [
      ['\\to', 'Right arrow', 'approaches', '->'],
      ['\\leftarrow', 'Left arrow', '', 'larr'],
      ['\\leftrightarrow', 'Left-right arrow', '', '<->'],
      ['\\Rightarrow', 'Implies', 'double arrow logic', '=>'],
      ['\\iff', 'If and only if', 'equivalent double arrow logic', '<=>'],
      ['\\mapsto', 'Maps to', 'function arrow', '|->'],
      ['\\uparrow', 'Up arrow', '', 'uarr'],
      ['\\downarrow', 'Down arrow', '', 'darr'],
      ['\\rightleftharpoons', 'Equilibrium', 'chemistry reversible arrow']
    ]
  };

  const TEMPLATES = [
    ['x=\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}', 'Quadratic formula', 'algebra roots'],
    ['a^2+b^2=c^2', 'Pythagorean theorem', 'geometry triangle'],
    ['m=\\frac{y_2-y_1}{x_2-x_1}', 'Slope of a line', 'gradient'],
    ['d=\\sqrt{(x_2-x_1)^2+(y_2-y_1)^2}', 'Distance formula', 'geometry'],
    ['\\frac{a}{\\sin A}=\\frac{b}{\\sin B}=\\frac{c}{\\sin C}', 'Law of sines', 'trigonometry'],
    ['c^2=a^2+b^2-2ab\\cos C', 'Law of cosines', 'trigonometry'],
    ['\\sin^2\\theta+\\cos^2\\theta=1', 'Pythagorean identity', 'trigonometry'],
    ['f\'(x)=\\lim_{h\\to 0}\\frac{f(x+h)-f(x)}{h}', 'Definition of derivative', 'calculus'],
    ['\\int_a^b f(x)\\,dx=F(b)-F(a)', 'Fundamental theorem of calculus', 'integral'],
    ['(x+y)^n=\\sum_{k=0}^{n}\\binom{n}{k}x^{n-k}y^k', 'Binomial theorem', 'algebra'],
    ['f(x)=\\sum_{n=0}^{\\infty}\\frac{f^{(n)}(a)}{n!}(x-a)^n', 'Taylor series', 'calculus'],
    ['\\bar{x}=\\frac{1}{n}\\sum_{i=1}^{n}x_i', 'Mean', 'average statistics'],
    ['\\sigma=\\sqrt{\\frac{1}{N}\\sum_{i=1}^{N}(x_i-\\mu)^2}', 'Standard deviation', 'statistics'],
    ['f(x)=\\frac{1}{\\sigma\\sqrt{2\\pi}}e^{-\\frac{(x-\\mu)^2}{2\\sigma^2}}', 'Normal distribution', 'gaussian statistics'],
    ['P(A\\mid B)=\\frac{P(B\\mid A)P(A)}{P(B)}', 'Bayes\' theorem', 'probability']
  ];

  /** Find entries matching every word of the query; name matches rank first. */
  function searchCatalog(query, limit = 8) {
    const q = query.trim().toLowerCase();
    if (!q) return [];
    const words = q.split(/\s+/);
    const all = [...STRUCTURES, ...GREEK, ...Object.values(SYMBOL_GROUPS).flat(), ...TEMPLATES];
    return all
      .map((entry, order) => {
        const [latex, name, keywords = '', typed = ''] = entry;
        const lowerName = name.toLowerCase();
        const text = `${lowerName} ${keywords.toLowerCase()} ${typed.toLowerCase()} ${latex.toLowerCase()}`;
        if (!words.every((w) => text.includes(w))) return null;
        let score = 3;
        if (name === query.trim()) score = -1;
        else if (lowerName === q || typed === query.trim()) score = 0;
        else if (lowerName.startsWith(q)) score = 1;
        else if (lowerName.includes(q)) score = 2;
        return { entry, score, order };
      })
      .filter(Boolean)
      .sort((a, b) => a.score - b.score || a.order - b.order)
      .slice(0, limit)
      .map((r) => r.entry);
  }

  /**
   * Put a \placeholder{} box in every blank cell of every matrix-like environment.
   * Walks the string so nested environments and escaped \& are left intact.
   */
  function fillEmptyCells(tex) {
    const GRID = /^(?:[a-zA-Z]*matrix\*?|array|cases|rcases|aligned)$/;
    const token = /\\begin\{([^}]*)\}(\{[^}]*\})?|\\end\{[^}]*\}|\\\\(?:\[[^\]]*\])?|\\[\s\S]|&|[^\\&]+/g;
    const stack = [];
    let out = '';
    const closeCell = () => {
      const top = stack[stack.length - 1];
      if (top && top.grid && out.slice(top.cellStart).trim() === '') out += '\\placeholder{}';
    };
    const openCell = () => {
      if (stack.length) stack[stack.length - 1].cellStart = out.length;
    };
    for (const match of tex.matchAll(token)) {
      const t = match[0];
      if (t.startsWith('\\begin{')) {
        // Only array takes a column argument; elsewhere a leading {..} is cell content.
        const isArray = match[1] === 'array';
        out += isArray ? t : `\\begin{${match[1]}}`;
        stack.push({ grid: GRID.test(match[1]), cellStart: out.length });
        if (!isArray && match[2]) out += match[2];
      } else if (t.startsWith('\\end{')) {
        closeCell();
        stack.pop();
        out += t;
      } else if (t === '&' || t.startsWith('\\\\')) {
        closeCell();
        out += t === '&' ? ' & ' : t + ' ';
        openCell();
      } else {
        out += t;
      }
    }
    return out;
  }

  const api = { STRUCTURES, GREEK, SYMBOL_GROUPS, TEMPLATES, searchCatalog, fillEmptyCells };
  root.MathJodCatalog = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : globalThis);
