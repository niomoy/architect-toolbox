/**
 * 建筑师工具集合 — 公共脚本
 * 所有工具可复用的通用函数
 */

// 命名空间：避免全局污染
window.ArchTools = window.ArchTools || {};

/**
 * DOM 工具
 */
ArchTools.$ = (selector, parent = document) => parent.querySelector(selector);
ArchTools.$$ = (selector, parent = document) => [...parent.querySelectorAll(selector)];

/**
 * 创建元素
 * @param {string} tag - 标签名
 * @param {object} attrs - 属性对象
 * @param {string|Node|Node[]} children - 子节点
 * @returns {HTMLElement}
 */
ArchTools.createElement = (tag, attrs = {}, children = null) => {
  const el = document.createElement(tag);
  Object.entries(attrs).forEach(([key, value]) => {
    if (key === 'className') {
      el.className = value;
    } else if (key.startsWith('on')) {
      el.addEventListener(key.slice(2).toLowerCase(), value);
    } else {
      el.setAttribute(key, value);
    }
  });
  if (children) {
    if (typeof children === 'string') {
      el.innerHTML = children;
    } else if (Array.isArray(children)) {
      children.forEach(child => el.appendChild(child));
    } else {
      el.appendChild(children);
    }
  }
  return el;
};

/**
 * 防抖
 * @param {Function} fn
 * @param {number} delay - 毫秒
 * @returns {Function}
 */
ArchTools.debounce = (fn, delay = 300) => {
  let timer = null;
  return function (...args) {
    clearTimeout(timer);
    timer = setTimeout(() => fn.apply(this, args), delay);
  };
};

/**
 * 节流
 * @param {Function} fn
 * @param {number} interval - 毫秒
 * @returns {Function}
 */
ArchTools.throttle = (fn, interval = 300) => {
  let lastTime = 0;
  return function (...args) {
    const now = Date.now();
    if (now - lastTime >= interval) {
      lastTime = now;
      fn.apply(this, args);
    }
  };
};

/**
 * 数值格式化
 * @param {number} num
 * @param {number} decimals - 小数位数
 * @returns {string}
 */
ArchTools.formatNumber = (num, decimals = 2) => {
  return Number(num).toFixed(decimals);
};

/**
 * 复制到剪贴板
 * @param {string} text
 * @returns {Promise<boolean>}
 */
ArchTools.copyToClipboard = async (text) => {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    // 降级方案
    const textarea = document.createElement('textarea');
    textarea.value = text;
    textarea.style.position = 'fixed';
    textarea.style.opacity = '0';
    document.body.appendChild(textarea);
    textarea.select();
    const success = document.execCommand('copy');
    document.body.removeChild(textarea);
    return success;
  }
};

/**
 * 显示简单提示
 * @param {string} message
 * @param {'success'|'warning'|'error'|'info'} type
 */
ArchTools.showToast = (message, type = 'info') => {
  const colors = {
    success: 'var(--color-success)',
    warning: 'var(--color-warning)',
    error: 'var(--color-danger)',
    info: 'var(--color-accent)',
  };

  const toast = document.createElement('div');
  toast.textContent = message;
  Object.assign(toast.style, {
    position: 'fixed',
    top: '24px',
    left: '50%',
    transform: 'translateX(-50%)',
    backgroundColor: colors[type] || colors.info,
    color: '#FFFFFF',
    padding: '10px 24px',
    borderRadius: '6px',
    fontSize: '14px',
    zIndex: '9999',
    opacity: '0',
    transition: 'opacity 300ms ease',
  });

  document.body.appendChild(toast);
  requestAnimationFrame(() => { toast.style.opacity = '1'; });

  setTimeout(() => {
    toast.style.opacity = '0';
    setTimeout(() => document.body.removeChild(toast), 300);
  }, 2000);
};
