'use strict'

const path = require('node:path')
const Mustache = require('mustache')
const { fail, CODES } = require('./errors')
const { DATE_PATTERNS, NUMBER_PATTERNS } = require('./patterns')

const LOCALES = { en: 'en-GB', ru: 'ru-RU', uk: 'uk-UA', az: 'az' }

function localeOf (lang) {
  return LOCALES[lang] || lang || 'en-GB'
}

function formatNumber (value, pattern, lang) {
  const options = NUMBER_PATTERNS[pattern] || NUMBER_PATTERNS.sum
  return new Intl.NumberFormat(localeOf(lang), options).format(value)
}

function formatDate (value, pattern, lang) {
  const options = DATE_PATTERNS[pattern] || DATE_PATTERNS.date
  return new Intl.DateTimeFormat(localeOf(lang), options).format(value)
}

function getDottedProperty (me, property) {
  let value = me
  for (const name of String(property).split('.')) {
    if (!value) throw new Error('Invalid property ' + name)
    value = value[name]
  }
  return value
}

/**
 * The same lambda contract as @unitybase/ubs `formatFunctions.js`:
 * `{{#$fs}}"path.to.field","pattern"{{/$fs}}`.
 */
function formatLambda (lang, format, fixFormat) {
  return function (val, render) {
    const me = this
    const data = render(val)
    const valueIsIterable = me !== null && typeof me === 'object' && !(me instanceof Date)
    if (!data) return data

    let args
    if (data === '""') {
      args = []
    } else {
      args = JSON.parse('[' + data + ']')
      if (!args.length) {
        throw new Error('format lambda needs one or two arguments, e.g. {{#$fs}}"amount","sum"{{/$fs}}')
      }
    }

    let value = valueIsIterable && args.length ? getDottedProperty(me, args[0]) : me
    if (fixFormat && value !== undefined && value !== null) {
      if (fixFormat === 'number') value = Number(value)
      else if (fixFormat === 'date' && !(value instanceof Date)) value = value ? new Date(value) : ''
    }

    if (typeof value === 'number') {
      const pattern = args.length > 1 ? args[1] : format || 'sum'
      const formatted = formatNumber(value, pattern, lang)
      if (format === 'sumDelim' && value < 0) {
        return '<span style="color: #ff0000;">' + formatted + '</span>'
      }
      return formatted
    }
    if (value instanceof Date) {
      return formatDate(value, args.length > 1 ? args[1] : format || 'date', lang)
    }
    return value ? '' + value : ''
  }
}

/** Adds the `$f`/`$fs`/`$fd`… helpers UB puts on the report data object. */
function addUbLambdas (data, lang = 'uk') {
  data.i18n = function () { return function (word) { return word } }
  data.$f = data.$$f = function () { return formatLambda(lang) }
  data.$fn = data.$$fn = function () { return formatLambda(lang, 'number', 'number') }
  data.$fs = data.$$fs = function () { return formatLambda(lang, 'sumDelim', 'number') }
  data.$crn = data.crn = function () { return formatLambda(lang, 'sum', 'number') }
  data.$fd = data.$$fd = function () { return formatLambda(lang, 'date', 'date') }
  data.$ft = data.$$ft = function () { return formatLambda(lang, 'time', 'date') }
  data.$fdt = data.$$fdt = function () { return formatLambda(lang, 'dateTime', 'date') }
  data.$fdts = data.$$fdts = function () { return formatLambda(lang, 'dateTimeFull', 'date') }
  return data
}

/**
 * Loads the real UB helpers from a project's node_modules, so verification runs
 * against exactly the code the server will run.
 * @param {string} nodeModulesDir the node_modules of a UnityBase application
 */
function loadProjectLambdas (nodeModulesDir) {
  const target = path.join(nodeModulesDir, '@unitybase', 'ubs', 'public', 'formatFunctions.js')
  let mod
  try {
    mod = require(target)
  } catch (cause) {
    fail(CODES.BAD_OPTION, `could not load UB format helpers from ${target}`, {
      hint: 'Point --ub-modules at the node_modules directory of a UnityBase application.',
      cause
    })
  }
  if (!global.UB) global.UB = { isServer: true, i18n: (w) => w }
  return (data, lang) => {
    mod.addBaseMustacheSysFunction(data, lang)
    mod.addMustacheSysFunction(data, lang)
    return data
  }
}

/**
 * Parses and renders a template, so a broken result never reaches disk.
 *
 * @param {string} template
 * @param {Object} data
 * @param {Object} [options]
 * @param {string} [options.lang='uk']
 * @param {string} [options.label='template']
 * @param {string} [options.ubModules] use the real UB helpers from this node_modules
 * @returns {{html: string, leftovers: string[]}}
 */
function verifyTemplate (template, data, options = {}) {
  const label = options.label || 'template'
  try {
    Mustache.parse(template)
  } catch (cause) {
    fail(CODES.TEMPLATE_INVALID, `${label} is not valid Mustache: ${cause.message}`, {
      hint: 'This is a bug in the converter or a placeholder the document closed in the wrong order.',
      cause
    })
  }

  const view = JSON.parse(JSON.stringify(data, (key, value) => value))
  // JSON round-trip turns Dates into strings; put the real Dates back.
  const restoreDates = (source, target) => {
    for (const key of Object.keys(source)) {
      const value = source[key]
      if (value instanceof Date) target[key] = new Date(value)
      else if (Array.isArray(value) && Array.isArray(target[key])) {
        value.forEach((item, i) => { if (item && typeof item === 'object' && target[key][i]) restoreDates(item, target[key][i]) })
      } else if (value && typeof value === 'object' && target[key]) restoreDates(value, target[key])
    }
  }
  restoreDates(data, view)

  const addLambdas = options.ubModules ? loadProjectLambdas(options.ubModules) : addUbLambdas
  addLambdas(view, options.lang || 'uk')

  let html
  try {
    html = Mustache.render(template, view)
  } catch (cause) {
    fail(CODES.RENDER_FAILED, `${label} failed to render with mustache: ${cause.message}`, {
      hint: 'Check the sample data: a `$fs` lambda needs the field it names to exist on the surrounding section item.',
      cause
    })
  }

  const leftovers = [...html.matchAll(/\{\{[^}]*\}\}/g)].map((m) => m[0])
  return { html, leftovers }
}

module.exports = { verifyTemplate, addUbLambdas, formatNumber, formatDate, loadProjectLambdas }
