"""Read calibration data using ASAP2 definitions and an Intel HEX image."""

import json
import math
import re
import struct
import tempfile
from contextlib import contextmanager
from decimal import Decimal, ROUND_HALF_UP, localcontext
from datetime import datetime
from pathlib import Path

import grpc
from intelhex import IntelHex
from pya2l.parser import A2lParser
from pya2l.protobuf.API_pb2_grpc import A2LStub


DATA_TYPES = {
    'UBYTE': 'B', 'SBYTE': 'b', 'UWORD': 'H', 'SWORD': 'h',
    'ULONG': 'I', 'SLONG': 'i', 'A_UINT64': 'Q', 'A_INT64': 'q',
    'FLOAT32_IEEE': 'f', 'FLOAT64_IEEE': 'd',
}


def value(node, key=None, default=0):
    if key is not None:
        node = node.get(key, default)
    while isinstance(node, dict):
        if 'Value' in node:
            node = node['Value']
        elif 'Source' in node:
            node = float(node['Source'])
        else:
            return default
    return node


def quoted(text):
    return '"' + str(text).replace('\\', '\\\\').replace('"', '\\"').replace('\n', '\\n').replace('\r', '\\r') + '"'


@contextmanager
def local_a2l_parser():
    with A2lParser() as parser:
        options = [('grpc.enable_http_proxy', 0),
                   ('grpc.max_receive_message_length', 4 * 1024 * 1024),
                   ('grpc.max_send_message_length', 4 * 1024 * 1024)]
        with grpc.insecure_channel(f'127.0.0.1:{parser.port}', options=options) as channel:
            parser._client = A2LStub(channel)
            yield parser


class CalibrationImage:
    def __init__(self, a2l_path, hex_path):
        self.a2l_path = Path(a2l_path)
        self.hex_path = Path(hex_path)
        source = self.a2l_path.read_bytes()
        try:
            text = source.decode('utf-8-sig')
        except UnicodeDecodeError:
            text = source.decode('latin-1')
        text = re.sub(r'"(?:[^"\\]|\\.)*"',
                      lambda match: re.sub(r'\\(?!["\x27\\nrt])', r'\\\\', match.group()), text)
        with local_a2l_parser() as parser:
            tree = parser.tree_from_a2l(text.encode('utf-8'))
            document = json.loads(parser.json_from_tree(tree))
        modules = document['PROJECT'].get('MODULE', [])
        if len(modules) != 1:
            raise ValueError('Select an A2L containing exactly one MODULE; multi-module decoding is not supported.')
        self.module = modules[0]
        self.common = self.module.get('MOD_COMMON', {})
        self.layouts = self.index('RECORD_LAYOUT')
        self.methods = self.index('COMPU_METHOD')
        self.tables = {**self.index('COMPU_VTAB'), **self.index('COMPU_VTAB_RANGE'), **self.index('COMPU_TAB')}
        self.characteristics = self.index('CHARACTERISTIC')
        self.axes = self.index('AXIS_PTS')
        self.memory = IntelHex(str(self.hex_path))
        self.addresses = set(self.memory.addresses())
        self.segments = self.memory.segments()
        self.axis_cache = {}
        self.coefficient_cache = {}
        self.functions = {}
        for function in self.module.get('FUNCTION', []):
            for identifier in function.get('DEF_CHARACTERISTIC', {}).get('Identifier', []):
                self.functions.setdefault(value(identifier), []).append(value(function, 'Name'))
        parameters = self.module.get('MOD_PAR', {})
        expected_epk = value(parameters.get('EPK', {}), 'Identifier', '')
        epk_addresses = parameters.get('ADDR_EPK', [])
        if expected_epk and epk_addresses:
            address = int(value(epk_addresses[0], 'Address'))
            if address in self.addresses:
                actual_epk = self.read_bytes(address, len(expected_epk)).decode('latin-1')
                if actual_epk != expected_epk:
                    raise ValueError('A2L and HEX software identifiers (EPK) do not match.')

    def index(self, keyword):
        return {value(entry, 'Name'): entry for entry in self.module.get(keyword, [])}

    def read_bytes(self, address, size):
        data = []
        for offset in range(size):
            current = address + offset
            if current not in self.addresses:
                raise ValueError(f'HEX has no data at 0x{current:X}. Check that A2L and HEX match.')
            data.append(self.memory[current])
        return bytes(data)

    def record_is_unmapped(self, owner, is_axis):
        address = int(value(owner, 'Address'))
        if address in self.addresses:
            return False
        if is_axis:
            counts = [int(value(owner, 'MaxAxisPoints'))]
            layout = self.layouts[value(owner, 'DepositR')]
        else:
            counts = [int(value(axis, 'MaxAxisPoints')) for axis in owner.get('AXIS_DESCR', [])]
            layout = self.layouts[value(owner, 'Deposit')]
        extent = 0
        for key, field in layout.items():
            if 'Position' not in field:
                continue
            size = struct.calcsize(DATA_TYPES[value(field, 'DataType')])
            if key.startswith('NO_AXIS_PTS_'):
                count = 1
            elif key.startswith('AXIS_PTS_'):
                count = counts['XY'.index(key[-1])]
            else:
                count = math.prod(counts) if counts else int(value(owner.get('NUMBER', {}), 'Number', 1))
            extent += size * count + size - 1
        return not any(start < address + max(extent, 1) and end > address for start, end in self.segments)

    def read_values(self, address, data_type, count, owner):
        if data_type not in DATA_TYPES:
            raise ValueError(f'Unsupported data type: {data_type}')
        byte_order = owner.get('BYTE_ORDER', self.common.get('BYTE_ORDER', {})).get('ByteOrder', 'MSB_LAST')
        if byte_order not in ('MSB_FIRST', 'MSB_LAST'):
            raise ValueError(f'Unsupported byte order: {byte_order}')
        code = DATA_TYPES[data_type]
        size = struct.calcsize(code)
        data = self.read_bytes(address, size * count)
        return list(struct.unpack(('>' if byte_order == 'MSB_FIRST' else '<') + str(count) + code, data))

    def convert(self, raw, conversion):
        if conversion == 'NO_COMPU_METHOD':
            return raw
        method = self.methods[conversion]
        kind = method['ConversionType']
        if kind == 'IDENTICAL':
            return raw
        if kind == 'LINEAR':
            coefficients = method['COEFFS_LINEAR']
            return value(coefficients, 'A') * raw + value(coefficients, 'B')
        if kind == 'RAT_FUNC':
            coefficients = method['COEFFS']
            if conversion not in self.coefficient_cache:
                self.coefficient_cache[conversion] = [Decimal(coefficients[key].get('Source', str(value(coefficients, key))))
                                                       for key in 'ABCDEF']
            coef_a, coef_b, coef_c, coef_d, coef_e, coef_f = self.coefficient_cache[conversion]
            with localcontext() as context:
                context.prec = 50
                decimal_raw = Decimal.from_float(raw) if isinstance(raw, float) else Decimal(raw)
                quadratic = decimal_raw * coef_d - coef_a
                linear = decimal_raw * coef_e - coef_b
                constant = decimal_raw * coef_f - coef_c
                if quadratic != 0:
                    raise ValueError(f'Ambiguous nonlinear rational conversion: {conversion}')
                if linear == 0:
                    raise ValueError(f'Singular rational conversion: {conversion}')
                return float(-constant / linear)
        if kind == 'TAB_VERB':
            table = self.tables[value(method['COMPU_TAB_REF'], 'ConversionTable')]
            for pair in table.get('InValOutVal', []):
                if value(pair, 'InVal') == raw:
                    return value(pair, 'OutVal', '')
            raise ValueError(f'No text mapping for {raw} in {conversion}')
        raise ValueError(f'Unsupported conversion type: {kind} ({conversion})')

    def scalar_values(self, name):
        owner = self.characteristics[name]
        if owner['Type'] not in ('VALUE', 'VAL_BLK'):
            raise ValueError(f'Unsupported characteristic type: {owner["Type"]}')
        if 'MATRIX_DIM' in owner:
            raise ValueError('Multidimensional value blocks are not supported.')
        layout = self.layouts[value(owner, 'Deposit')]
        if set(layout) - {'Name', 'FNC_VALUES', 'STATIC_RECORD_LAYOUT'}:
            raise ValueError(f'Unsupported scalar record layout: {value(owner, "Deposit")}')
        field = layout['FNC_VALUES']
        if value(field, 'AddressType') != 'DIRECT':
            raise ValueError('Indirect calibration addresses are not supported.')
        count = int(value(owner.get('NUMBER', {}), 'Number', 1 if owner['Type'] == 'VALUE' else 0))
        if not 0 < count <= 1000000:
            raise ValueError(f'Invalid scalar/array length: {count}')
        raw = self.read_values(int(value(owner, 'Address')), value(field, 'DataType'), count, owner)
        if 'BIT_MASK' in owner:
            mask = int(value(owner['BIT_MASK'], 'Mask'))
            if not mask:
                raise ValueError('A calibration BIT_MASK cannot be zero.')
            shift = (mask & -mask).bit_length() - 1
            raw = [(int(item) & mask) >> shift for item in raw]
        converted = [self.convert(item, value(owner, 'Conversion')) for item in raw]
        if any(isinstance(item, float) and not math.isfinite(item) for item in converted):
            raise ValueError(f'Non-finite calibration value: {name}')
        return converted

    def formatted(self, values, owner, conversion=None):
        method = self.methods.get(conversion or value(owner, 'Conversion'), {})
        format_string = value(owner.get('FORMAT', {}), 'FormatString', value(method, 'Format', ''))
        match = re.fullmatch(r'%\d+\.(\d+)', format_string)
        precision = int(match.group(1)) if match else None
        result = []
        for item in values:
            if isinstance(item, str):
                result.append(quoted(item))
            elif not math.isfinite(item):
                raise ValueError('Non-finite calibration value.')
            elif precision is not None:
                with localcontext() as context:
                    context.prec = 350
                    decimal_value = Decimal.from_float(item) if isinstance(item, float) else Decimal(item)
                    rounded = decimal_value.quantize(Decimal(1).scaleb(-precision), rounding=ROUND_HALF_UP)
                    result.append(format(rounded, 'f'))
            else:
                result.append(str(item))
        return result

    def record(self, owner, layout, counts, function_count=0):
        supported = {'Name', 'STATIC_RECORD_LAYOUT', 'FNC_VALUES', 'AXIS_PTS_X', 'AXIS_PTS_Y',
                     'NO_AXIS_PTS_X', 'NO_AXIS_PTS_Y'}
        if set(layout) - supported:
            raise ValueError(f'Unsupported record layout: {value(layout, "Name")}')
        fields = [(key, field) for key, field in layout.items() if 'Position' in field]
        positions = [int(value(field, 'Position')) for key, field in fields]
        if len(set(positions)) != len(positions):
            raise ValueError('Overlapping record-layout positions.')
        address = int(value(owner, 'Address'))
        result = {}
        static = 'STATIC_RECORD_LAYOUT' in layout
        allocated = dict(counts)
        for key, field in sorted(fields, key=lambda item: int(value(item[1], 'Position'))):
            data_type = value(field, 'DataType')
            if data_type not in DATA_TYPES:
                raise ValueError(f'Unsupported data type: {data_type}')
            if value(field, 'AddressType', 'DIRECT') != 'DIRECT' or value(field, 'Addressing', 'DIRECT') != 'DIRECT':
                raise ValueError('Indirect calibration addresses are not supported.')
            size = struct.calcsize(DATA_TYPES[data_type])
            alignment_key = ('FLOAT32_IEEE' if data_type == 'FLOAT32_IEEE' else
                             'FLOAT64_IEEE' if data_type == 'FLOAT64_IEEE' else
                             {1: 'BYTE', 2: 'WORD', 4: 'LONG', 8: 'INT64'}[size])
            alignment = int(value(layout.get('ALIGNMENT_' + alignment_key,
                                  self.common.get('ALIGNMENT_' + alignment_key, {})), 'AlignmentBorder', 1))
            if alignment < 1:
                raise ValueError('Invalid record alignment.')
            address += (-address) % alignment
            if key.startswith('NO_AXIS_PTS_'):
                count = 1
            elif key.startswith('AXIS_PTS_'):
                count = counts[key[-1]]
            else:
                count = math.prod(counts.values()) if counts else function_count
            if not 0 < count <= 1000000:
                raise ValueError(f'Invalid data count: {count}')
            result[key] = self.read_values(address, data_type, count, owner)
            advance = count
            if key.startswith('NO_AXIS_PTS_'):
                axis = key[-1]
                actual = int(result[key][0])
                if not 0 < actual <= counts[axis]:
                    raise ValueError(f'Invalid {axis} axis length {actual}; maximum is {counts[axis]}.')
                counts[axis] = actual
            elif key.startswith('AXIS_PTS_'):
                if value(field, 'IndexIncr', 'INDEX_INCR') != 'INDEX_INCR':
                    raise ValueError('Decreasing axis storage is not supported.')
                if static:
                    advance = allocated[key[-1]]
            address += size * advance
        return result

    def axis_values(self, name):
        if name not in self.axis_cache:
            owner = self.axes[name]
            if value(owner.get('DEPOSIT', {}), 'Mode', 'ABSOLUTE') != 'ABSOLUTE':
                raise ValueError('Difference-encoded axes are not supported.')
            counts = {'X': int(value(owner, 'MaxAxisPoints'))}
            record = self.record(owner, self.layouts[value(owner, 'DepositR')], counts)
            raw = record['AXIS_PTS_X']
            self.axis_cache[name] = [self.convert(item, value(owner, 'Conversion')) for item in raw]
        return self.axis_cache[name]

    def fixed_axis(self, descriptor):
        if 'FIX_AXIS_PAR' in descriptor:
            parameters = descriptor['FIX_AXIS_PAR']
            offset = value(parameters, 'Offset')
            distance = 2 ** value(parameters, 'Shift')
            count = int(value(parameters, 'Numberapo'))
            raw = [offset + distance * index for index in range(count)]
        elif 'FIX_AXIS_PAR_DIST' in descriptor:
            parameters = descriptor['FIX_AXIS_PAR_DIST']
            count = int(value(parameters, 'Numberapo'))
            raw = [value(parameters, 'Offset') + value(parameters, 'Distance') * index for index in range(count)]
        else:
            raise ValueError('Unsupported fixed-axis definition.')
        if not 0 < count <= int(value(descriptor, 'MaxAxisPoints')):
            raise ValueError('Invalid fixed-axis length.')
        return [self.convert(item, value(descriptor, 'Conversion')) for item in raw]

    def block(self, name, owner, is_axis=False):
        lines = []
        if is_axis:
            values = self.axis_values(name)
            lines.append(f'STUETZSTELLENVERTEILUNG {name} {len(values)}')
            payload = [('ST_TX/X' if isinstance(values[0], str) else 'ST/X', self.formatted(values, owner))]
        elif owner['Type'] in ('VALUE', 'VAL_BLK'):
            values = self.scalar_values(name)
            suffix = f' {len(values)}' if owner['Type'] == 'VAL_BLK' else ''
            lines.append(('FESTWERTEBLOCK' if suffix else 'FESTWERT') + ' ' + name + suffix)
            payload = [('TEXT' if isinstance(values[0], str) else 'WERT', self.formatted(values, owner))]
        elif owner['Type'] == 'ASCII':
            count = int(value(owner.get('NUMBER', {}), 'Number'))
            if not 0 < count <= 1000000:
                raise ValueError('Invalid ASCII length.')
            text = self.read_bytes(int(value(owner, 'Address')), count).split(b'\0', 1)[0].decode('latin-1')
            lines.append(f'TEXTSTRING {name}')
            payload = [('TEXT', [quoted(text)])]
        elif owner['Type'] in ('CURVE', 'MAP'):
            descriptors = owner.get('AXIS_DESCR', [])
            expected = 1 if owner['Type'] == 'CURVE' else 2
            if len(descriptors) != expected:
                raise ValueError('Missing or unexpected axis descriptors.')
            axes = {}
            counts = {}
            for axis, descriptor in zip('XY', descriptors):
                attribute = descriptor['Attribute']
                if value(descriptor.get('DEPOSIT', {}), 'Mode', 'ABSOLUTE') != 'ABSOLUTE':
                    raise ValueError('Difference-encoded axes are not supported.')
                if attribute == 'COM_AXIS':
                    axes[axis] = self.axis_values(value(descriptor['AXIS_PTS_REF'], 'AxisPoints'))
                elif attribute == 'FIX_AXIS':
                    axes[axis] = self.fixed_axis(descriptor)
                elif attribute != 'STD_AXIS':
                    raise ValueError(f'Unsupported axis type: {attribute}')
                counts[axis] = len(axes[axis]) if axis in axes else int(value(descriptor, 'MaxAxisPoints'))
            layout = self.layouts[value(owner, 'Deposit')]
            record = self.record(owner, layout, counts)
            for axis, descriptor in zip('XY', descriptors):
                if axis not in axes:
                    axes[axis] = [self.convert(item, value(descriptor, 'Conversion')) for item in record['AXIS_PTS_' + axis]]
            raw = record['FNC_VALUES']
            mode = layout['FNC_VALUES']['IndexMode']
            if mode not in ('ROW_DIR', 'COLUMN_DIR'):
                raise ValueError(f'Unsupported map ordering: {mode}')
            if expected == 2 and mode == 'COLUMN_DIR':
                raw = [raw[index_x * counts['Y'] + index_y]
                       for index_y in range(counts['Y']) for index_x in range(counts['X'])]
            values = [self.convert(item, value(owner, 'Conversion')) for item in raw]
            prefix = ('FEST' if all(item['Attribute'] == 'FIX_AXIS' for item in descriptors) else
                      'GRUPPEN' if any(item['Attribute'] == 'COM_AXIS' for item in descriptors) else '')
            lines.append(prefix + ('KENNLINIE' if expected == 1 else 'KENNFELD') + ' ' + name +
                         ' ' + ' '.join(str(counts[axis]) for axis in axes))
            payload = []
            for axis, descriptor in zip('XY', descriptors):
                if descriptor['Attribute'] == 'COM_AXIS':
                    lines.append('*SST' + axis + ' ' + value(descriptor['AXIS_PTS_REF'], 'AxisPoints'))
                if expected == 1 or axis == 'X':
                    axis_keyword = ('ST_TX/' if isinstance(axes[axis][0], str) else 'ST/') + axis
                    payload.append((axis_keyword, self.formatted(axes[axis], descriptor, value(descriptor, 'Conversion'))))
            keyword = 'TEXT' if isinstance(values[0], str) else 'WERT'
            formatted_values = self.formatted(values, owner)
            if expected == 2:
                descriptor = descriptors[1]
                y_values = self.formatted(axes['Y'], descriptor, value(descriptor, 'Conversion'))
                for index, y_value in enumerate(y_values):
                    payload.append(('ST_TX/Y' if isinstance(axes['Y'][0], str) else 'ST/Y', [y_value]))
                    payload.append((keyword, formatted_values[index * counts['X']:(index + 1) * counts['X']]))
            else:
                payload.append((keyword, formatted_values))
        else:
            raise ValueError(f'Unsupported characteristic type: {owner["Type"]}')
        lines.append(' LANGNAME ' + quoted(value(owner, 'LongIdentifier', '')))
        if name in self.functions:
            lines.append(' FUNKTION ' + ' '.join(self.functions[name]))
        method = self.methods.get(value(owner, 'Conversion'), {})
        if method:
            lines.append(' EINHEIT_W ' + quoted(value(method, 'Unit', '')))
        for keyword, entries in payload:
            for start in range(0, len(entries), 6):
                lines.append(' ' + keyword + ' ' + ' '.join(entries[start:start + 6]))
        lines.append('END')
        return '\n'.join(lines) + '\n\n'

    def metadata_header(self):
        parameters = self.module.get('MOD_PAR', {})
        fields = [('Version', 'VERSION', 'VersionIdentifier'), ('ECU', 'ECU', 'ControlUnit'),
                  ('CPU type', 'CPU_TYPE', 'Cpu'), ('EPK', 'EPK', 'Identifier'),
                  ('Customer number', 'CUSTOMER_NO', 'Number')]
        lines = ['* Creation date: ' + datetime.now().strftime('%d-%m-%Y %H:%M:%S')]
        for label, keyword, field in fields:
            entry = value(parameters.get(keyword, {}), field, '')
            if entry:
                lines.append('* ' + label + ': ' + str(entry))
        return '\n'.join(lines) + '\n'


def generate_dcm(a2l_path, hex_path, output_path, allow_missing=False, omissions=None):
    output_path = Path(output_path)
    if output_path.suffix.lower() != '.dcm' or output_path.resolve() in (Path(a2l_path).resolve(), Path(hex_path).resolve()):
        raise ValueError('Generated output must be a separate .dcm file.')
    image = CalibrationImage(a2l_path, hex_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    errors = []
    missing = []
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8', dir=output_path.parent,
                                         suffix='.tmp', delete=False) as stream:
            temporary = Path(stream.name)
            stream.write('* encoding="UTF-8"\n* Created by VDAS - Vehicle Diagnostics Assessment Studio\n')
            stream.write('* WARNING - INTERIM USE ONLY: Not an official ETAS-generated engineering deliverable.\n')
            stream.write(image.metadata_header())
            stream.write('* Dataset: ' + Path(hex_path).stem + '\n')
            stream.write('* Source A2L: ' + str(Path(a2l_path).resolve()) + '\n')
            stream.write('* Source HEX: ' + str(Path(hex_path).resolve()) + '\n')
            stream.write('KONSERVIERUNG_FORMAT 2.0\n\n')
            for entries, is_axis in ((image.axes, True), (image.characteristics, False)):
                for name, owner in sorted(entries.items()):
                    try:
                        if allow_missing and image.record_is_unmapped(owner, is_axis):
                            missing.append(name)
                            stream.write('* Unavailable in HEX: ' + name + '\n')
                            continue
                        stream.write(image.block(name, owner, is_axis))
                    except (ValueError, KeyError, OverflowError, ZeroDivisionError) as error:
                        errors.append(f'{name}: {error}')
            if errors:
                details = '\n'.join(errors[:15])
                raise ValueError(f'DCM generation failed for {len(errors)} calibrations. No partial DCM was saved.\n' + details)
            if len(missing) == len(image.axes) + len(image.characteristics):
                raise ValueError('No A2L calibration addresses are present in the HEX. Check that the files match.')
        temporary.replace(output_path)
    finally:
        if temporary is not None and temporary.exists():
            temporary.unlink()
    if omissions is not None:
        omissions.extend(missing)
    return output_path